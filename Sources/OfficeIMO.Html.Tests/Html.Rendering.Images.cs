using System.Text;
using OfficeIMO.Drawing;
using OfficeIMO.Html;
using OfficeIMO.Html.Pdf;
using OfficeIMO.Tests.Pdf;
using PdfCore = OfficeIMO.Pdf;
using Xunit;
using OfficeIMO.TestSupport;

namespace OfficeIMO.Tests;

public sealed partial class HtmlRenderingTests {
    [Fact]
    public void HtmlPdf_UnpreparableImageReportsOmission() {
        string data = Convert.ToBase64String(Encoding.ASCII.GetBytes("GIF89a"));
        string html = "<p>Before image</p><img src='data:image/gif;base64," + data
            + "' alt='Unpreparable thumbnail'><p>After image</p>";

        HtmlPdfRenderRequestResult result = HtmlConversionDocument.Parse(html).RenderPdf(
            HtmlRenderRequest.Create(HtmlRenderIntentProfile.PrintPaged, HtmlRenderEncoder.Pdf));
        byte[] pdf = result.Value.ToBytes();

        Assert.Contains("After image", PdfCore.PdfDocument.Load(new System.IO.MemoryStream(pdf)).ExtractText(), StringComparison.Ordinal);
        Assert.Contains(result.Output.Warnings, warning =>
            warning.Code == HtmlPdfDiagnosticCodes.ImagePayloadOmitted
            && warning.LossKind == OfficeConversionLossKind.Omission);
    }

    [Theory]
    [InlineData("")]
    [InlineData("opacity:.5")]
    [InlineData("clip-path:inset(0)")]
    public void HtmlPdf_ImageOnlySemanticGroupWithUnpreparablePayloadDoesNotCreateEmptyStructure(string imageStyle) {
        string data = Convert.ToBase64String(Encoding.ASCII.GetBytes("GIF89a"));
        string html = "<a href='#target'></a><p id='target'><img style='" + imageStyle
            + "' src='data:image/gif;base64," + data + "' alt=''></p>";
        HtmlPdfRenderRequestResult result = HtmlConversionDocument.Parse(html).RenderPdf(
            HtmlRenderRequest.Create(HtmlRenderIntentProfile.PrintPaged, HtmlRenderEncoder.Pdf));
        byte[] pdf = result.Value.ToBytes();

        Assert.Equal("%PDF-", Encoding.ASCII.GetString(pdf, 0, 5));
        PdfCore.PdfDocumentInfo info = PdfCore.PdfInspector.Inspect(pdf);
        Assert.Contains(info.NamedDestinations, destination => destination.Name == "html-fragment:target");
        PdfCore.PdfTaggedContentInfo tagged = Assert.IsType<PdfCore.PdfTaggedContentInfo>(info.TaggedContent);
        Assert.DoesNotContain(tagged.StructureElements, element => element.StructureType == "P");
        Assert.Contains(result.Output.Warnings, warning =>
            warning.Code == HtmlPdfDiagnosticCodes.ImagePayloadOmitted
            && warning.LossKind == OfficeConversionLossKind.Omission);
    }

    [Fact]
    public void HtmlPdf_TruncatedImageOmitsPayloadWithReportedLoss() {
        byte[] invalidPng = PdfPngTestImages.CreateRgbPng(10, 10);
        int imageDataChunk = Encoding.ASCII.GetString(invalidPng).IndexOf("IDAT", StringComparison.Ordinal);
        Assert.True(imageDataChunk >= 4);
        invalidPng[imageDataChunk - 4] = 0x7F;
        string html = "<p>Before image</p><img src='data:image/png;base64,"
            + Convert.ToBase64String(invalidPng) + "' alt='Broken thumbnail'><p>After image</p>";

        HtmlPdfRenderRequestResult result = HtmlConversionDocument.Parse(html).RenderPdf(
            HtmlRenderRequest.Create(HtmlRenderIntentProfile.PrintPaged, HtmlRenderEncoder.Pdf));
        byte[] pdf = result.Value.ToBytes();

        Assert.Equal("%PDF-", Encoding.ASCII.GetString(pdf, 0, 5));
        Assert.Contains("After image", PdfCore.PdfDocument.Load(new System.IO.MemoryStream(pdf)).ExtractText(), StringComparison.Ordinal);
        Assert.Contains(result.Output.Warnings, warning =>
            warning.Code == HtmlPdfDiagnosticCodes.ImagePayloadOmitted
            && warning.LossKind == OfficeConversionLossKind.Omission);
    }

    [Fact]
    public void HtmlPdf_ZeroSizeImageFallbackLeavesTheNextVisibleLabelPrintable() {
        const string html = "<div style='font-size:0'><img src='lost.png' alt='HiddenAuto'>"
            + "<img width='48' height='20' src='absent.png' alt='HiddenFixed'></div>"
            + "<p>Visible</p>";
        using var pdf = HtmlConversionDocument.Parse(html).ToPdf();
        string text = PdfCore.PdfReadDocument.Open(pdf.ToBytes()).ExtractText();
        Assert.Contains("Visible", text, StringComparison.Ordinal);
        Assert.DoesNotContain("Hidden", text, StringComparison.Ordinal);
    }

    [Fact]
    public void HtmlPdf_MissingImageAlternativeWithLineBreaksRemainsPrintable() {
        const string html = "<img src='missing.png' alt='Heliopause movie&#13;&#10;  unavailable' style='width:180px;height:40px'>";

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html, new HtmlRenderOptions {
            Mode = HtmlRenderMode.Continuous,
            ViewportWidth = 200D,
            Margins = HtmlRenderMargins.All(0D)
        });
        string alternative = string.Concat(EnumerateRenderVisuals(rendered.Pages[0].Visuals).OfType<HtmlRenderText>()
            .Where(text => text.SemanticRole == "figure-alternative-text")
            .Select(text => text.Text));
        Assert.Equal("Heliopause movie unavailable", alternative);

        byte[] pdf = (HtmlConversionDocument.Parse(html).ToPdf()).ToBytes();
        string printable = string.Concat(PdfCore.PdfReadDocument.Open(pdf).ExtractText()
            .Where(character => !char.IsWhiteSpace(character)));
        Assert.Contains("Heliopausemovieunavailable", printable, StringComparison.Ordinal);
    }

    [Fact]
    public void HtmlRender_MissingImageAlternativeWrapsWithinItsImageBox() {
        const string html = """
            <img src="missing.jpg"
                 alt="Beginning with a view from above the inner solar system, the camera flies toward the distant planet and its moons."
                 style="display:block;width:200px;height:96px;object-fit:cover;font:12px/16px Arial;background:#20262c;color:white">
            """;

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html, new HtmlRenderOptions {
            Mode = HtmlRenderMode.Continuous,
            ViewportWidth = 220D,
            Margins = HtmlRenderMargins.All(0D)
        });
        HtmlRenderText[] lines = EnumerateRenderVisuals(rendered.Pages[0].Visuals).OfType<HtmlRenderText>()
            .Where(text => text.SemanticRole == "figure-alternative-text")
            .ToArray();

        Assert.True(lines.Length >= 3);
        Assert.All(lines, line => Assert.InRange(line.Y + line.Height, 0D, 96D));
        Assert.Contains("Beginning with a view", string.Join(" ", lines.Select(line => line.Text)), StringComparison.Ordinal);
        HtmlRenderClipGroup alternativeClip = Assert.Single(EnumerateRenderVisuals(rendered.Pages[0].Visuals)
            .OfType<HtmlRenderClipGroup>(), group => group.Source?.EndsWith(":alternative-clip", StringComparison.Ordinal) == true);
        Assert.Equal(96D, alternativeClip.ClipHeight);
    }

    [Fact]
    public void HtmlPdf_ClippedMissingImageRetainsCompleteAlternativeText() {
        const string html = "<img src='missing.jpg' alt='A distant planet and its moons' "
            + "style='display:block;width:80px;height:16px;font:12px/16px Arial'>";

        byte[] pdf = (HtmlConversionDocument.Parse(html).ToPdf(new HtmlPdfExportOptions {
            Margins = HtmlRenderMargins.All(0D)
        })).ToBytes();
        string extracted = string.Concat(PdfCore.PdfDocument.Load(new System.IO.MemoryStream(pdf)).ExtractText()
            .Where(character => !char.IsWhiteSpace(character)));

        Assert.Contains("Adistantplanetanditsmoons", extracted, StringComparison.Ordinal);
    }

    [Fact]
    public void HtmlPdf_LongMissingImageAlternativeHasBoundedWrappedVisualsAndRetainsText() {
        string alternative = new string('A', 1500) + " END";
        string html = "<img src='missing.jpg' alt='" + alternative
            + "' style='display:block;width:80px;height:16px;font:12px/16px Arial'>";

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html, new HtmlRenderOptions {
            Mode = HtmlRenderMode.Continuous,
            ViewportWidth = 120D,
            Margins = HtmlRenderMargins.All(0D)
        });
        HtmlRenderText[] text = EnumerateRenderVisuals(rendered.Pages[0].Visuals).OfType<HtmlRenderText>()
            .Where(visual => visual.SemanticRole == "figure-alternative-text")
            .ToArray();
        Assert.InRange(text.Length, 2, 1025);
        Assert.Equal(alternative, string.Concat(text.Select(visual => visual.Text)));

        byte[] pdf = (HtmlConversionDocument.Parse(html).ToPdf(new HtmlPdfExportOptions {
            Margins = HtmlRenderMargins.All(0D)
        })).ToBytes();
        string extracted = PdfCore.PdfReadDocument.Open(pdf).ExtractText();
        Assert.Contains("END", extracted, StringComparison.Ordinal);
    }

    [Fact]
    public void HtmlRender_MissingImageAlternativePreservesNonbreakingSpace() {
        const string html = "<img src='missing.png' alt='Heliopause&#160;movie&#13;&#10; unavailable' style='width:180px;height:40px'>";

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html, new HtmlRenderOptions {
            Mode = HtmlRenderMode.Continuous,
            ViewportWidth = 200D,
            Margins = HtmlRenderMargins.All(0D)
        });
        string alternative = string.Concat(EnumerateRenderVisuals(rendered.Pages[0].Visuals).OfType<HtmlRenderText>()
            .Where(text => text.SemanticRole == "figure-alternative-text")
            .Select(text => text.Text));
        Assert.Equal("Heliopause\u00A0movie unavailable", alternative);
    }

    [Fact]
    public void HtmlRender_MissingImagePreservesAuthoredBackgroundAndLinkArea() {
        const string html = """
            <style>:root{--fallback:#20262c}img{background-color:var(--fallback);color:white}</style>
            <a href="https://example.com/missing"><img src="missing.png" alt="Unavailable" style="display:block;width:120px;height:70px"></a>
            """;
        var options = new HtmlRenderOptions {
            Mode = HtmlRenderMode.Continuous,
            ViewportWidth = 140D,
            Margins = HtmlRenderMargins.All(0D),
            BackgroundColor = OfficeColor.White
        };

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html, options);
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(rendered.Pages[0].CreateDrawing());
        Assert.Equal(OfficeColor.FromRgb(32, 38, 44), raster.GetPixel(110, 50));

        byte[] pdf = (HtmlConversionDocument.Parse(html).ToPdf(new HtmlPdfExportOptions {
            Margins = HtmlRenderMargins.All(0D)
        })).ToBytes();
        Assert.Contains(PdfCore.PdfInspector.Inspect(pdf).LinkAnnotations,
            link => link.Uri == "https://example.com/missing" && link.X2 - link.X1 > 50D);
    }

    [Fact]
    public void HtmlRender_DecorativeImagesShareTheirAnchorTextDescription() {
        string html = "<a href='https://example.com/report'>" +
            string.Concat(Enumerable.Repeat("<img src='missing.png' alt='' width='2' height='2'>", 40)) +
            "Read report</a>";
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html, new HtmlRenderOptions {
            Mode = HtmlRenderMode.Continuous,
            ViewportWidth = 200D,
            Margins = HtmlRenderMargins.All(0D)
        });

        HtmlRenderShape[] imageLinks = rendered.Pages.SelectMany(page => EnumerateRenderVisuals(page.Visuals))
            .OfType<HtmlRenderShape>()
            .Where(shape => shape.LinkUri == "https://example.com/report" && shape.Source == "Read report")
            .ToArray();
        Assert.Equal(40, imageLinks.Length);
    }

    [Fact]
    public void HtmlRender_InlineSvgReceivesHostDocumentCssAndCustomProperties() {
        const string html = "<style>svg{--accent:#ff0000} svg .host-painted{fill:var(--accent);stroke:#0000ff;stroke-width:2}</style>"
            + "<svg id='art' viewBox='0 0 20 10' style='width:40px;height:20px'>"
            + "<rect class='host-painted' width='20' height='10'/></svg>";
        var options = new HtmlRenderOptions {
            Mode = HtmlRenderMode.Continuous,
            ViewportWidth = 80D,
            ViewportHeight = 40D,
            Margins = HtmlRenderMargins.All(0D),
            BackgroundColor = OfficeColor.Transparent
        };

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html), options);
        HtmlRenderDrawing drawing = Assert.Single(rendered.Pages[0].Visuals.OfType<HtmlRenderDrawing>());
        OfficeDrawingGroup clip = Assert.IsType<OfficeDrawingGroup>(Assert.Single(drawing.Drawing.Elements));
        OfficeDrawingEffectGroup fitted = Assert.IsType<OfficeDrawingEffectGroup>(Assert.Single(clip.InnerDrawing.Elements));
        OfficeDrawingShape shape = Assert.Single(fitted.InnerDrawing.Shapes);

        Assert.Equal(OfficeColor.Red, shape.Shape.FillColor);
        Assert.Equal(OfficeColor.Blue, shape.Shape.StrokeColor);
        Assert.Equal(2D, shape.Shape.StrokeWidth);
    }

    [Fact]
    public void HtmlRender_IntrinsiclessInlineSvgUsesCssViewportAndRetainsBoxBackgroundAndLineStroke() {
        const string html = "<body style='margin:0'><style>svg{display:block;width:500px;height:60px;background-color:#888}</style>"
            + "<svg><line x1='10' y1='30' x2='300' y2='30' style='stroke:blue;stroke-width:20'/></svg></body>";
        var options = new HtmlRenderOptions {
            Mode = HtmlRenderMode.Continuous,
            ViewportWidth = 520D,
            ViewportHeight = 80D,
            Margins = HtmlRenderMargins.All(0D),
            BackgroundColor = OfficeColor.Transparent
        };

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html), options);

        Assert.Contains(rendered.Pages[0].Visuals.OfType<HtmlRenderShape>(), visual =>
            visual.Shape.FillColor == OfficeColor.FromRgb(136, 136, 136));
        HtmlRenderDrawing drawing = Assert.Single(rendered.Pages[0].Visuals.OfType<HtmlRenderDrawing>());
        OfficeDrawingShape line = Assert.Single(drawing.Drawing.Shapes);
        Assert.Equal(OfficeColor.Blue, line.Shape.StrokeColor);
        Assert.Equal(20D, line.Shape.StrokeWidth);
        Assert.DoesNotContain(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.SvgContentUnsupported);
    }

    [Fact]
    public void HtmlRender_InlineSvgViewBoxUsesCssViewportWithUniformFit() {
        const string html = "<body style='margin:0'><svg viewBox='0 0 100 50' style='display:block;width:500px;height:300px'>"
            + "<rect x='10' y='5' width='20' height='10' fill='red'/></svg></body>";
        var options = new HtmlRenderOptions {
            Mode = HtmlRenderMode.Continuous,
            ViewportWidth = 520D,
            ViewportHeight = 320D,
            Margins = HtmlRenderMargins.All(0D)
        };

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html), options);

        HtmlRenderDrawing visual = Assert.Single(rendered.Pages[0].Visuals.OfType<HtmlRenderDrawing>());
        Assert.Equal(500D, visual.Drawing.Width);
        Assert.Equal(300D, visual.Drawing.Height);
        OfficeDrawingGroup clip = Assert.IsType<OfficeDrawingGroup>(Assert.Single(visual.Drawing.Elements));
        OfficeDrawingEffectGroup fitted = Assert.IsType<OfficeDrawingEffectGroup>(Assert.Single(clip.InnerDrawing.Elements));
        Assert.Equal(5D, fitted.Transform.M11, 6);
        Assert.Equal(5D, fitted.Transform.M22, 6);
        Assert.Equal(25D, fitted.Transform.OffsetY, 6);
    }

    [Fact]
    public void HtmlRender_InlineSvgObjectFitUsesPaintedObjectViewport() {
        const string html = "<body style='margin:0'><svg viewBox='0 0 100 50' "
            + "style='display:block;width:500px;height:300px;object-fit:contain'>"
            + "<rect width='100' height='50' fill='red'/></svg></body>";
        var options = new HtmlRenderOptions {
            Mode = HtmlRenderMode.Continuous,
            ViewportWidth = 520D,
            ViewportHeight = 320D,
            Margins = HtmlRenderMargins.All(0D)
        };

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html), options);

        HtmlRenderDrawing visual = Assert.Single(rendered.Pages[0].Visuals.OfType<HtmlRenderDrawing>());
        Assert.Equal(25D, visual.Y, 6);
        Assert.Equal(500D, visual.Width, 6);
        Assert.Equal(250D, visual.Height, 6);
        Assert.Equal(500D, visual.Drawing.Width, 6);
        Assert.Equal(250D, visual.Drawing.Height, 6);
        OfficeDrawingGroup clip = Assert.IsType<OfficeDrawingGroup>(Assert.Single(visual.Drawing.Elements));
        OfficeDrawingEffectGroup fitted = Assert.IsType<OfficeDrawingEffectGroup>(Assert.Single(clip.InnerDrawing.Elements));
        Assert.Equal(5D, fitted.Transform.M11, 6);
        Assert.Equal(5D, fitted.Transform.M22, 6);
        Assert.Equal(0D, fitted.Transform.OffsetY, 6);
    }

    [Fact]
    public void HtmlRender_InlineSvgCoverUsesUncroppedPaintedViewport() {
        const string html = "<body style='margin:0'><svg id='covered-inline' viewBox='0 0 20 10' "
            + "style='display:block;width:10px;height:12px;object-fit:cover;object-position:right center'>"
            + "<rect width='10' height='10' fill='red'/><rect x='10' width='10' height='10' fill='blue'/></svg></body>";
        var options = new HtmlRenderOptions {
            Mode = HtmlRenderMode.Continuous,
            ViewportWidth = 20D,
            ViewportHeight = 20D,
            Margins = HtmlRenderMargins.All(0D)
        };

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html), options);

        HtmlRenderClipGroup clip = Assert.Single(rendered.Pages[0].Visuals.OfType<HtmlRenderClipGroup>(),
            group => group.Source == "svg#covered-inline:object-fit-clip");
        HtmlRenderDrawing painted = Assert.Single(clip.Visuals.OfType<HtmlRenderDrawing>());
        Assert.Equal(10D, clip.Width, 6);
        Assert.Equal(24D, painted.Width, 6);
        Assert.Equal(12D, painted.Height, 6);
        Assert.Equal(24D, painted.Drawing.Width, 6);
        Assert.Equal(12D, painted.Drawing.Height, 6);
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(rendered.Pages[0].CreateDrawing());
        Assert.Equal(OfficeColor.Blue, raster.GetPixel(5, 6));
    }

    [Fact]
    public void HtmlRender_OversizedAuthoredInlineSvgCannotReachRasterCodec() {
        const string html = "<body style='margin:0'><svg width='1000000' style='display:block;width:500px;height:60px'>"
            + "<rect width='10' height='10' filter='url(#blur)'/></svg></body>";
        var options = new HtmlRenderOptions {
            Mode = HtmlRenderMode.Continuous,
            ViewportWidth = 520D,
            ViewportHeight = 80D,
            Margins = HtmlRenderMargins.All(0D),
            ImageCodec = new SvgFallbackCodec()
        };

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html), options);

        Assert.DoesNotContain(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.SvgRasterFallback);
        Assert.Contains(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.SvgContentUnsupported);
    }

    [Fact]
    public void HtmlRender_BoundedInlineSvgCanUseCallerRasterFallback() {
        const string html = "<body style='margin:0'><svg viewBox='0 0 10 4' style='display:block;width:100px;height:40px'>"
            + "<rect width='10' height='4' fill='red'/><customPaint/></svg></body>";
        var options = new HtmlRenderOptions {
            Mode = HtmlRenderMode.Continuous,
            ViewportWidth = 120D,
            ViewportHeight = 60D,
            Margins = HtmlRenderMargins.All(0D),
            ImageCodec = new SvgFallbackCodec()
        };

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html), options);

        Assert.Contains(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.SvgRasterFallback);
        Assert.Single(Assert.Single(rendered.Pages[0].Visuals.OfType<HtmlRenderDrawing>()).Drawing.Images);
    }

    [Fact]
    public void HtmlImages_ImageOrientationIsConsistentAcrossManagedSceneAndCssOverride() {
        var source = new OfficeRasterImage(2, 1);
        source.SetPixel(0, 0, OfficeColor.Red);
        source.SetPixel(1, 0, OfficeColor.Blue);
        byte[] jpeg = OfficeJpegCodec.Encode(source, new OfficeJpegEncodeOptions {
            Quality = 100,
            Subsampling = OfficeJpegSubsampling.Y444,
            Metadata = new OfficeJpegMetadata(exif: CreateHtmlExifOrientation(6))
        });
        string data = Convert.ToBase64String(jpeg);
        string html = "<body style='margin:0'>"
            + $"<img id='from-image' src='data:image/jpeg;base64,{data}' style='display:block'>"
            + $"<img id='none' src='data:image/jpeg;base64,{data}' style='display:block;image-orientation:none'>"
            + $"<img id='density' src='data:image/jpeg;base64,{data}' style='display:block;image-resolution:2dppx'>"
            + "</body>";
        var options = new HtmlRenderOptions {
            Mode = HtmlRenderMode.Continuous,
            ViewportWidth = 20D,
            ViewportHeight = 20D,
            Margins = HtmlRenderMargins.All(0D),
            BackgroundColor = OfficeColor.Transparent
        };

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html), options);
        HtmlRenderImage oriented = Assert.Single(rendered.Pages[0].Visuals.OfType<HtmlRenderImage>(), item => item.Source == "img#from-image");
        HtmlRenderImage raw = Assert.Single(rendered.Pages[0].Visuals.OfType<HtmlRenderImage>(), item => item.Source == "img#none");
        HtmlRenderImage density = Assert.Single(rendered.Pages[0].Visuals.OfType<HtmlRenderImage>(), item => item.Source == "img#density");

        Assert.Equal("image/png", oriented.ContentType);
        Assert.Equal(1D, oriented.Width, 3);
        Assert.Equal(2D, oriented.Height, 3);
        Assert.Equal(2D, raw.Width, 3);
        Assert.Equal(1D, raw.Height, 3);
        Assert.Equal(0.5D, density.Width, 3);
        Assert.Equal(1D, density.Height, 3);
        Assert.True(HtmlComputedStyleEngine.IsApplicableSupports("(image-orientation:from-image)"));
        Assert.True(HtmlComputedStyleEngine.IsApplicableSupports("(image-orientation:none)"));
        Assert.True(HtmlComputedStyleEngine.IsApplicableSupports("(image-resolution:192dpi)"));
        Assert.True(HtmlComputedStyleEngine.IsApplicableSupports("(image-resolution:2dppx)"));
        Assert.True(HtmlComputedStyleEngine.IsApplicableSupports("(image-resolution:2x)"));
        Assert.False(HtmlComputedStyleEngine.IsApplicableSupports("(image-orientation:90deg)"));
        Assert.False(HtmlComputedStyleEngine.IsApplicableSupports("(image-resolution:snap)"));
        Assert.DoesNotContain(rendered.Diagnostics, item => item.Code == HtmlRenderDiagnosticCodes.ReplacedElementValueUnsupported);
    }

    [Fact]
    public void HtmlImages_DefaultResolutionUsesOneCssPixelPerImagePixel() {
        var source = new OfficeRasterImage(300, 1);
        byte[] jpeg = OfficeJpegCodec.Encode(source, new OfficeJpegEncodeOptions { DpiX = 300D, DpiY = 300D });
        string data = Convert.ToBase64String(jpeg);
        string html = "<body style='margin:0'>"
            + $"<img id='default' src='data:image/jpeg;base64,{data}' style='display:block'>"
            + $"<img id='metadata' src='data:image/jpeg;base64,{data}' style='display:block;image-resolution:from-image'>"
            + $"<img id='explicit' src='data:image/jpeg;base64,{data}' style='display:block;image-resolution:2dppx'>"
            + "</body>";
        var options = new HtmlRenderOptions {
            Mode = HtmlRenderMode.Continuous,
            ViewportWidth = 320D,
            ViewportHeight = 20D,
            Margins = HtmlRenderMargins.All(0D)
        };

        IReadOnlyList<HtmlRenderImage> images = HtmlRenderTestDriver.Render(html, options).Pages[0].Visuals.OfType<HtmlRenderImage>().ToList();

        Assert.Equal(300D, Assert.Single(images, image => image.Source == "img#default").Width, 3);
        Assert.Equal(96D, Assert.Single(images, image => image.Source == "img#metadata").Width, 3);
        Assert.Equal(150D, Assert.Single(images, image => image.Source == "img#explicit").Width, 3);
    }

    [Theory]
    [InlineData("bogus")]
    [InlineData("0dpi")]
    public void HtmlImages_InvalidExplicitResolutionIsDiscardedToInitialOneDppx(string resolution) {
        var source = new OfficeRasterImage(300, 1);
        byte[] jpeg = OfficeJpegCodec.Encode(source, new OfficeJpegEncodeOptions { DpiX = 300D, DpiY = 300D });
        string html = "<body style='margin:0'><img id='invalid' src='data:image/jpeg;base64,"
            + Convert.ToBase64String(jpeg) + "' style='display:block;image-resolution:" + resolution + "'></body>";

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html, new HtmlRenderOptions {
            Mode = HtmlRenderMode.Continuous,
            ViewportWidth = 320D,
            ViewportHeight = 20D,
            Margins = HtmlRenderMargins.All(0D)
        });

        Assert.Equal(300D, Assert.Single(rendered.Pages[0].Visuals.OfType<HtmlRenderImage>()).Width, 3);
        Assert.DoesNotContain(rendered.Diagnostics, diagnostic =>
            diagnostic.Code == HtmlRenderDiagnosticCodes.ReplacedElementValueUnsupported);
        Assert.False(HtmlComputedStyleEngine.IsApplicableSupports("(image-resolution:" + resolution + ")"));
    }

    [Fact]
    public void HtmlImages_InvalidMetadataDeclarationsRetainInheritedComputedValues() {
        const string html = "<div style='image-orientation:none;image-resolution:300dpi'>"
            + "<img style='image-orientation:banana;image-resolution:banana'></div>";
        var document = HtmlConversionDocument.Parse(html).CreateDocumentForRendering();
        IReadOnlyDictionary<AngleSharp.Dom.IElement, HtmlComputedStyle> computed = HtmlComputedStyleEngine.Compute(document);
        AngleSharp.Dom.IElement image = document.QuerySelector("img")!;
        HtmlComputedStyle imageStyle = computed[image];
        var styles = new HtmlComputedStyleSet(computed, new Dictionary<AngleSharp.Dom.IElement, HtmlPseudoElementStylePair>());
        var resolver = new HtmlRenderStyleResolver(styles, new HtmlRenderOptions(), new HtmlDiagnosticReport(), _ => double.NaN);
        HtmlRenderBoxStyle parent = resolver.Resolve(document.QuerySelector("div")!, 320D);
        HtmlRenderBoxStyle resolved = resolver.Resolve(image, 320D, parent);

        Assert.Equal("none", imageStyle.GetValue("image-orientation"));
        Assert.Equal("300dpi", imageStyle.GetValue("image-resolution"));
        Assert.False(resolved.ApplyEmbeddedImageOrientation);
        Assert.Equal(300D, resolved.ImageResolutionDpi);
        Assert.False(HtmlComputedStyleEngine.IsApplicableSupports("(image-orientation:banana)"));
        Assert.False(HtmlComputedStyleEngine.IsApplicableSupports("(image-resolution:banana)"));
    }

    [Fact]
    public void HtmlImages_SvgPartialIntrinsicDimensionsUseViewBoxRatioInSharedLayout() {
        const string svgSource = "<svg xmlns='http://www.w3.org/2000/svg' width='200' viewBox='0 0 100 50'><rect width='100' height='50' fill='red'/></svg>";
        string data = Convert.ToBase64String(Encoding.UTF8.GetBytes(svgSource));
        string html = "<body style='margin:0'><img id='svg-image' src='data:image/svg+xml;base64," + data + "' alt='vector'></body>";
        var options = new HtmlRenderOptions {
            Mode = HtmlRenderMode.Continuous,
            ViewportWidth = 220D,
            ViewportHeight = 120D,
            Margins = HtmlRenderMargins.All(0D),
            BackgroundColor = OfficeColor.Transparent
        };

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html), options);
        HtmlRenderDrawing image = Assert.Single(EnumerateRenderVisuals(rendered.Pages[0].Visuals).OfType<HtmlRenderDrawing>(), item => item.Source == "img#svg-image");
        string exportedSvg = Encoding.UTF8.GetString(HtmlConversionDocument.Parse(html).ToImage(options.WithFormat(OfficeImageExportFormat.Svg)).Bytes);

        Assert.Equal(200D, image.Width, 3);
        Assert.Equal(100D, image.Height, 3);
        Assert.Single(DrawingTestTraversal.Elements(image.Drawing).OfType<OfficeDrawingShape>());
        Assert.Contains("<rect", exportedSvg, StringComparison.Ordinal);
        Assert.DoesNotContain("data:image/svg+xml", exportedSvg, StringComparison.Ordinal);
        Assert.DoesNotContain(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.SvgContentUnsupported);
    }

    [Fact]
    public void HtmlImages_SvgPrimitivesAndLocalReferencesFlowAsNativeVectorsAcrossPngSvgAndSearchablePdf() {
        const string svgSource = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 40 20'><defs><symbol id='marker' viewBox='0 0 2 2'><rect width='2' height='2' fill='currentColor'/></symbol></defs><path d='M0 0h20v20H0z' fill='red'/><circle cx='30' cy='10' r='8' fill='blue'/><path d='M22 10A8 6 30 0 1 38 10' fill='none' stroke='black'/><use href='#marker' style='fill:red;color:lime' transform='translate(18 8) scale(2)'/><text x='20' y='18' font-size='4' text-anchor='middle' textLength='20' lengthAdjust='spacingAndGlyphs' fill='black' transform='translate(0 -1)'>Svg<tspan font-weight='bold'>LabelX</tspan></text></svg>";
        string data = Convert.ToBase64String(Encoding.UTF8.GetBytes(svgSource));
        string html = "<body style='margin:0'><img id='vector' src='data:image/svg+xml;base64," + data + "' style='display:block;width:80px;height:40px'><div style='font-size:6px;line-height:8px'>SvgPdf</div></body>";
        var options = new HtmlRenderOptions {
            Mode = HtmlRenderMode.Continuous,
            ViewportWidth = 90D,
            ViewportHeight = 55D,
            Margins = HtmlRenderMargins.All(0D),
            BackgroundColor = OfficeColor.Transparent
        };

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html), options);
        HtmlRenderDrawing vector = Assert.Single(rendered.Pages[0].Visuals.OfType<HtmlRenderDrawing>(), visual => visual.Source == "img#vector");
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(rendered.Pages[0].CreateDrawing());
        string exportedSvg = Encoding.UTF8.GetString(HtmlConversionDocument.Parse(html).ToImage(options.WithFormat(OfficeImageExportFormat.Svg)).Bytes);
        HtmlPdfExportOptions pdfOptions = new HtmlPdfExportOptions();
        pdfOptions = new HtmlPdfExportOptions {
            Mode = HtmlRenderMode.Paged,
            PageSize = new OfficePageSize(global::OfficeIMO.OfficeLength.Inches(90D / HtmlRenderOptions.CssPixelsPerInch), global::OfficeIMO.OfficeLength.Inches(55D / HtmlRenderOptions.CssPixelsPerInch)),
            HonorCssPageRules = false,
            Margins = HtmlRenderMargins.All(0D),
            BackgroundColor = OfficeColor.Transparent
        };
        byte[] pdf = (OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToPdf(pdfOptions)).ToBytes();
        string pdfText = string.Concat(PdfCore.PdfDocument.Load(new System.IO.MemoryStream(pdf)).ExtractText().Where(character => !char.IsWhiteSpace(character)));

        Assert.Equal(4, DrawingTestTraversal.Elements(vector.Drawing).OfType<OfficeDrawingShape>().Count());
        string[] svgTextRuns = DrawingTestTraversal.Elements(vector.Drawing).OfType<OfficeDrawingText>()
            .Select(text => text.Text)
            .ToArray();
        Assert.Equal(new[] { "Svg", "LabelX" }, svgTextRuns);
        Assert.Equal(OfficeColor.Red, raster.GetPixel(10, 10));
        Assert.Equal(OfficeColor.Blue, raster.GetPixel(60, 20));
        Assert.Equal(OfficeColor.Lime, raster.GetPixel(40, 20));
        OfficeRasterImage svgRaster = RasterizeHtmlImageSvg(exportedSvg);
        Assert.Equal(OfficeColor.Red, svgRaster.GetPixel(10, 10));
        Assert.Equal(OfficeColor.Blue, svgRaster.GetPixel(60, 20));
        Assert.Equal(OfficeColor.Lime, svgRaster.GetPixel(40, 20));
        Assert.True(OfficePngReader.TryDecode(HtmlConversionDocument.Parse(html).ToImage(options).Bytes, out OfficeRasterImage? pngRaster));
        Assert.Equal(OfficeColor.Red, pngRaster!.GetPixel(10, 10));
        Assert.Equal(OfficeColor.Blue, pngRaster.GetPixel(60, 20));
        Assert.Equal(OfficeColor.Lime, pngRaster.GetPixel(40, 20));
        System.Xml.Linq.XNamespace svgNamespace = "http://www.w3.org/2000/svg";
        string svgText = string.Concat(System.Xml.Linq.XDocument.Parse(exportedSvg).Descendants(svgNamespace + "text")
            .Select(text => text.Value)
            .Concat(System.Xml.Linq.XDocument.Parse(exportedSvg).Descendants()
                .Select(element => (string?)element.Attribute("aria-label") ?? string.Empty)));
        Assert.Contains("SvgLabelX", string.Concat(svgText.Where(character => !char.IsWhiteSpace(character))), StringComparison.Ordinal);
        Assert.DoesNotContain("data:image/", exportedSvg, StringComparison.Ordinal);
        Assert.Contains("SvgPdf", pdfText, StringComparison.Ordinal);
        Assert.Contains("SvgLabelX", pdfText, StringComparison.Ordinal);
        Assert.Empty(PdfCore.PdfImageExtractor.ExtractImages(pdf));
        Assert.DoesNotContain(OfficeIMO.Html.HtmlConversionDocument.Parse(html).ConvertToPdfWithEvidence(pdfOptions).Report.Warnings, warning => warning.Severity == OfficeDiagnosticSeverity.Error);
    }

    [Fact]
    public void HtmlImages_SvgMasksAndBlendModesUseSharedDrawingEffectsWithoutFallbackDiagnostics() {
        const string svgSource = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 10 4'><defs>"
            + "<mask id='half' maskUnits='userSpaceOnUse' maskContentUnits='userSpaceOnUse' style='mask-type:luminance'><rect width='5' height='4' fill='white'/></mask>"
            + "</defs><rect width='10' height='4' fill='blue'/><g mask='url(#half)' style='mix-blend-mode:multiply'>"
            + "<rect width='10' height='4' fill='red'/></g></svg>";
        string data = Convert.ToBase64String(Encoding.UTF8.GetBytes(svgSource));
        string html = "<body style='margin:0'><img id='effects' src='data:image/svg+xml;base64," + data
            + "' style='display:block;width:100px;height:40px'></body>";
        var options = new HtmlRenderOptions { Mode = HtmlRenderMode.Continuous, ViewportWidth = 100D, ViewportHeight = 40D, Margins = HtmlRenderMargins.All(0D) };

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html), options);
        string exportedSvg = HtmlConversionDocument.Parse(html).ToSvg(options);
        byte[] png = HtmlConversionDocument.Parse(html).ToImage(options).Bytes;
        var pdfOptions = new HtmlPdfExportOptions(options);
        PdfCore.PdfDocumentConversionResult pdfResult = HtmlConversionDocument.Parse(html).ConvertToPdfWithEvidence(pdfOptions);
        byte[] pdf = pdfResult.ToBytes();
        OfficeRasterImage pdfRaster = OfficeDrawingRasterRenderer.Render(
            PdfCore.PdfPageImageRenderer.RenderPage(pdf),
            background: OfficeColor.White);

        Assert.DoesNotContain(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.SvgContentUnsupported);
        OfficeRasterImage svgRaster = RasterizeHtmlImageSvg(exportedSvg);
        Assert.True(OfficePngReader.TryDecode(png, out OfficeRasterImage? pngRaster));
        Assert.True(svgRaster.GetPixel(20, 15).B < 40);
        Assert.True(svgRaster.GetPixel(60, 15).B > 180);
        Assert.True(pngRaster!.GetPixel(20, 15).B < 40);
        Assert.True(pngRaster.GetPixel(60, 15).B > 180);
        Assert.True(pdfRaster.GetPixel(20, 15).B < 40);
        Assert.True(pdfRaster.GetPixel(60, 15).B > 180);
        Assert.Contains(pdfResult.Report.Warnings, warning => warning.Code == "HtmlPdfDrawingEffectRasterized");
        Assert.Contains(PdfCore.PdfImageExtractor.ExtractImages(pdf), image => image.IsImageFile && image.ContentType == "image/png");
    }

    [Fact]
    public void HtmlImages_SvgDropShadowsRemainManagedVectorEffectsAcrossOutputs() {
        const string svgSource = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 12 10'><defs>"
            + "<filter id='shadow'><feDropShadow dx='2' dy='1' stdDeviation='1' flood-color='red' flood-opacity='.8'/></filter>"
            + "</defs><rect x='2' y='2' width='4' height='4' fill='blue' filter='url(#shadow)'/></svg>";
        string data = Convert.ToBase64String(Encoding.UTF8.GetBytes(svgSource));
        string html = "<body style='margin:0'><img id='filtered-vector' src='data:image/svg+xml;base64," + data
            + "' style='display:block;width:120px;height:100px'></body>";
        var options = new HtmlRenderOptions {
            Mode = HtmlRenderMode.Continuous,
            ViewportWidth = 120D,
            ViewportHeight = 100D,
            Margins = HtmlRenderMargins.All(0D)
        };

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html), options);
        HtmlRenderDrawing visual = Assert.Single(rendered.Pages[0].Visuals.OfType<HtmlRenderDrawing>());
        string exportedSvg = HtmlConversionDocument.Parse(html).ToSvg(options);
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(rendered.Pages[0].CreateDrawing());
        PdfCore.PdfDocumentConversionResult pdfResult = HtmlConversionDocument.Parse(html)
            .ConvertToPdfWithEvidence(new HtmlPdfExportOptions(options));
        byte[] pdf = pdfResult.ToBytes();

        Assert.DoesNotContain(rendered.Diagnostics, diagnostic => diagnostic.Code is HtmlRenderDiagnosticCodes.SvgContentUnsupported or HtmlRenderDiagnosticCodes.SvgRasterFallback);
        Assert.Empty(visual.Drawing.Images);
        Assert.Contains("fill=\"#FF0000\"", exportedSvg, StringComparison.Ordinal);
        Assert.Contains("fill=\"#0000FF\"", exportedSvg, StringComparison.Ordinal);
        Assert.True(raster.GetPixel(35, 35).B > 200, raster.GetPixel(35, 35).ToString());
        Assert.True(raster.GetPixel(80, 50).R > raster.GetPixel(80, 50).B, raster.GetPixel(80, 50).ToString());
        Assert.Empty(PdfCore.PdfImageExtractor.ExtractImages(pdf));
        Assert.DoesNotContain(pdfResult.Report.Warnings, warning => warning.Code == "HtmlPdfDrawingEffectRasterized");
    }

    [Fact]
    public void HtmlImages_InlineSvgUsesTheSharedVectorEngineAcrossOutputs() {
        const string html = "<body style='margin:0'><svg aria-label='Inline vector proof' viewBox='0 0 12 10' "
            + "style='display:block;width:120px;height:100px' xmlns='http://www.w3.org/2000/svg'><defs>"
            + "<filter id='shadow'><feDropShadow dx='2' dy='1' stdDeviation='1' flood-color='red' flood-opacity='.8'/></filter>"
            + "</defs><rect x='2' y='2' width='4' height='4' fill='blue' filter='url(#shadow)'/>"
            + "<foreignObject x='1' y='7' width='10' height='2'><div xmlns='http://www.w3.org/1999/xhtml' "
            + "style='font:1.5px/2px Arial;color:navy'>InlineForeign</div></foreignObject></svg></body>";
        var options = new HtmlRenderOptions {
            Mode = HtmlRenderMode.Continuous,
            ViewportWidth = 120D,
            ViewportHeight = 100D,
            Margins = HtmlRenderMargins.All(0D)
        };

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html), options);
        HtmlRenderDrawing visual = Assert.Single(rendered.Pages[0].Visuals.OfType<HtmlRenderDrawing>());
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(visual.Drawing);
        string exportedSvg = HtmlConversionDocument.Parse(html).ToSvg(options);
        byte[] pdf = (HtmlConversionDocument.Parse(html).ToPdf(new HtmlPdfExportOptions(options))).ToBytes();
        string extracted = string.Concat(PdfCore.PdfDocument.Load(new System.IO.MemoryStream(pdf)).ExtractText().Where(character => !char.IsWhiteSpace(character)));

        Assert.DoesNotContain(rendered.Diagnostics, diagnostic => diagnostic.Code is HtmlRenderDiagnosticCodes.SvgContentUnsupported or HtmlRenderDiagnosticCodes.SvgRasterFallback);
        Assert.Empty(visual.Drawing.Images);
        Assert.Contains("fill=\"#FF0000\"", exportedSvg, StringComparison.Ordinal);
        Assert.Contains("fill=\"#0000FF\"", exportedSvg, StringComparison.Ordinal);
        Assert.True(raster.GetPixel(35, 35).B > 200, raster.GetPixel(35, 35).ToString());
        Assert.True(raster.GetPixel(80, 50).R > raster.GetPixel(80, 50).B, raster.GetPixel(80, 50).ToString());
        Assert.Contains("InlineForeign", extracted, StringComparison.Ordinal);
        Assert.Empty(PdfCore.PdfImageExtractor.ExtractImages(pdf));
    }

    [Fact]
    public void HtmlImages_SvgForeignObjectUsesBoundedHtmlLayoutAndStaysSearchable() {
        const string svgSource = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 20 12'>"
            + "<foreignObject x='2' y='2' width='14' height='8'>"
            + "<div xmlns='http://www.w3.org/1999/xhtml' style='box-sizing:border-box;width:14px;height:8px;background:lime;color:navy;font:6px/8px Arial'>FX</div>"
            + "</foreignObject></svg>";
        string data = Convert.ToBase64String(Encoding.UTF8.GetBytes(svgSource));
        string html = "<body style='margin:0'><img id='foreign-html' src='data:image/svg+xml;base64," + data
            + "' style='display:block;width:100px;height:60px'></body>";
        var options = new HtmlRenderOptions {
            Mode = HtmlRenderMode.Continuous,
            ViewportWidth = 100D,
            ViewportHeight = 60D,
            Margins = HtmlRenderMargins.All(0D)
        };

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html), options);
        HtmlRenderDrawing visual = Assert.Single(rendered.Pages[0].Visuals.OfType<HtmlRenderDrawing>());
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(rendered.Pages[0].CreateDrawing());
        string exportedSvg = HtmlConversionDocument.Parse(html).ToSvg(options);
        byte[] pdf = (HtmlConversionDocument.Parse(html).ToPdf(new HtmlPdfExportOptions(options))).ToBytes();
        string extracted = string.Concat(PdfCore.PdfDocument.Load(new System.IO.MemoryStream(pdf)).ExtractText().Where(character => !char.IsWhiteSpace(character)));

        Assert.DoesNotContain(rendered.Diagnostics, diagnostic => diagnostic.Code is HtmlRenderDiagnosticCodes.SvgContentUnsupported or HtmlRenderDiagnosticCodes.SvgRasterFallback);
        Assert.Empty(visual.Drawing.Images);
        OfficeColor foreignBackground = raster.GetPixel(75, 45);
        Assert.True(foreignBackground.G > 100 && foreignBackground.G > foreignBackground.R && foreignBackground.G > foreignBackground.B, foreignBackground.ToString());
        byte[] exportedSvgBytes = Encoding.UTF8.GetBytes(exportedSvg);
        HtmlSvgPaintAssertions.TextPaint(HtmlSvgPaintAssertions.Read(exportedSvgBytes), exportedSvgBytes, "FX");
        Assert.Equal("FX", extracted);
        Assert.Empty(PdfCore.PdfImageExtractor.ExtractImages(pdf));
        Assert.Equal(4, options.Clone().MaxSvgForeignObjectDepth);
        Assert.Equal(1000, options.Clone().MaxSvgForeignObjectHtmlNodes);
    }

    [Fact]
    public void HtmlImages_SvgForeignObjectDepthAndNodeLimitsAreValidated() {
        var options = new HtmlRenderOptions { MaxSvgForeignObjectDepth = 0 };
        Assert.Throws<ArgumentOutOfRangeException>(() => HtmlRenderTestDriver.Render("<p>x</p>", options));

        options.MaxSvgForeignObjectDepth = 1;
        options.MaxSvgForeignObjectHtmlNodes = 0;
        Assert.Throws<ArgumentOutOfRangeException>(() => HtmlRenderTestDriver.Render("<p>x</p>", options));
    }

    [Fact]
    public void HtmlImages_SvgForeignObjectRecursionAndDomWorkStayBounded() {
        const string deepestSvg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 8 6'>"
            + "<foreignObject width='8' height='6'><div xmlns='http://www.w3.org/1999/xhtml'>Deep</div></foreignObject></svg>";
        string deepestData = Convert.ToBase64String(Encoding.UTF8.GetBytes(deepestSvg));
        string outerSvg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 10 8'>"
            + "<foreignObject width='10' height='8'><img xmlns='http://www.w3.org/1999/xhtml' src='data:image/svg+xml;base64,"
            + deepestData + "' style='width:8px;height:6px'/></foreignObject></svg>";
        string recursiveHtml = "<img src='data:image/svg+xml;base64,"
            + Convert.ToBase64String(Encoding.UTF8.GetBytes(outerSvg)) + "'>";
        var recursiveOptions = new HtmlRenderOptions {
            Mode = HtmlRenderMode.Continuous,
            ViewportWidth = 20D,
            ViewportHeight = 20D,
            Margins = HtmlRenderMargins.All(0D),
            MaxSvgForeignObjectDepth = 1
        };

        HtmlRenderDocument recursive = HtmlRenderTestDriver.Render(recursiveHtml, recursiveOptions);
        Assert.Contains(recursive.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.SvgContentUnsupported);

        string manyNodes = string.Concat(Enumerable.Repeat("<span>x</span>", 20));
        string nodeSvg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 20 10'>"
            + "<foreignObject width='20' height='10'><div xmlns='http://www.w3.org/1999/xhtml'>"
            + manyNodes + "</div></foreignObject></svg>";
        string nodeHtml = "<img src='data:image/svg+xml;base64,"
            + Convert.ToBase64String(Encoding.UTF8.GetBytes(nodeSvg)) + "'>";
        var nodeOptions = new HtmlRenderOptions {
            Mode = HtmlRenderMode.Continuous,
            ViewportWidth = 20D,
            ViewportHeight = 10D,
            Margins = HtmlRenderMargins.All(0D),
            MaxSvgForeignObjectHtmlNodes = 12
        };

        HtmlRenderDocument boundedNodes = HtmlRenderTestDriver.Render(nodeHtml, nodeOptions);
        Assert.Contains(boundedNodes.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.SvgContentUnsupported);
    }

    [Fact]
    public void HtmlImages_UsesDiagnosedCallerCodecFallbackForUnsupportedSvgFilters() {
        const string svgSource = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 10 4'><rect width='10' height='4' fill='red' filter='url(#blur)'/></svg>";
        string data = Convert.ToBase64String(Encoding.UTF8.GetBytes(svgSource));
        string html = "<img id='filtered' src='data:image/svg+xml;base64," + data + "' style='width:100px;height:40px'>";
        var options = new HtmlRenderOptions {
            Mode = HtmlRenderMode.Continuous,
            ViewportWidth = 100D,
            ViewportHeight = 40D,
            Margins = HtmlRenderMargins.All(0D),
            ImageCodec = new SvgFallbackCodec()
        };

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html), options);
        string exportedSvg = HtmlConversionDocument.Parse(html).ToSvg(options);

        HtmlDiagnostic fallback = Assert.Single(rendered.NativeDiagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.SvgRasterFallback);
        Assert.Equal(OfficeConversionLossKind.Approximation, fallback.LossKind);
        Assert.DoesNotContain(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.SvgContentUnsupported);
        HtmlRenderDrawing visual = Assert.Single(rendered.Pages[0].Visuals.OfType<HtmlRenderDrawing>());
        Assert.Single(visual.Drawing.Images);
        Assert.Equal(OfficeColor.Purple, RasterizeHtmlImageSvg(exportedSvg).GetPixel(50, 20));
        Assert.True(OfficePngReader.TryDecode(HtmlConversionDocument.Parse(html).ToImage(options).Bytes, out OfficeRasterImage? png));
        Assert.Equal(OfficeColor.Purple, png!.GetPixel(50, 20));
    }

    [Fact]
    public void HtmlImages_CallerCodecSvgFallbackUsesAnInternalResourceBudget() {
        const string svgSource = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 10 4'><rect width='10' height='4' fill='red' filter='url(#blur)'/></svg>";
        string data = Convert.ToBase64String(Encoding.UTF8.GetBytes(svgSource));
        string html = "<img src='data:image/svg+xml;base64," + data + "' style='width:100px;height:40px'>";
        var options = new HtmlRenderOptions {
            Mode = HtmlRenderMode.Continuous,
            ViewportWidth = 100D,
            ViewportHeight = 40D,
            Margins = HtmlRenderMargins.All(0D),
            ImageCodec = new SvgFallbackCodec(),
            MaxOutputBytes = 16
        };

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html), options);
        Assert.Contains(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.SvgRasterFallback);

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
            HtmlConversionDocument.Parse(html).ToImage(options.WithFormat(OfficeImageExportFormat.Png)));
        Assert.Equal(nameof(OfficeImageExportOptions.MaxOutputBytes), exception.LimitName);
        Assert.Equal(16, exception.Limit);
    }

    [Fact]
    public void HtmlImages_UsesCallerCodecWhenManagedSvgParsingFails() {
        string data = Convert.ToBase64String(Encoding.UTF8.GetBytes("<svg-not-supported-by-managed-reader/>"));
        string html = "<img id='codec-svg' src='data:image/svg+xml;base64," + data + "' style='width:50px;height:20px'>";
        var options = new HtmlRenderOptions {
            Mode = HtmlRenderMode.Continuous,
            ViewportWidth = 60D,
            ViewportHeight = 30D,
            Margins = HtmlRenderMargins.All(0D),
            ImageCodec = new SvgFallbackCodec()
        };

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html), options);

        HtmlDiagnostic fallback = Assert.Single(rendered.NativeDiagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.SvgRasterFallback);
        Assert.Contains("managed-parse-failed", fallback.Detail, StringComparison.Ordinal);
        Assert.DoesNotContain(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.SvgContentUnsupported);
        Assert.Single(Assert.Single(rendered.Pages[0].Visuals.OfType<HtmlRenderDrawing>()).Drawing.Images);
    }

    [Fact]
    public void HtmlImageExport_KeepsCallerCodecInsideTheRenderDeadline() {
        // An inspected, valid LZMA TIFF reaches the caller codec; malformed
        // bytes are rejected by the shared PDF raster owner before that seam.
        const string data = "SUkqAFAAAAD9N3pYWgAAAP8S2UECAQMBACEBFnkgxO7gAv8ADV0Af4A8Fz4mR/wBtzwgAAAAAAAAASGABgAAAADtKJuoAAr8AgAAAAAAWVoKAAABAwABAAAAEAAAAAEBAwABAAAAEAAAAAIBAwADAAAAzgAAAAMBAwABAAAAbYgAAAYBAwABAAAAAgAAABEBBAABAAAACAAAABUBAwABAAAAAwAAABYBAwABAAAAEAAAABcBBAABAAAASAAAABwBAwABAAAAAQAAAAAAAAAIAAgACAA=";
        string html = "<img src='data:image/tiff;base64," + data + "' style='width:20px;height:20px'>";
        var timeout = TimeSpan.FromMilliseconds(50D);
        var options = new HtmlRenderOptions {
            Mode = HtmlRenderMode.Continuous,
            ViewportWidth = 30D,
            ViewportHeight = 30D,
            Margins = HtmlRenderMargins.All(0D),
            RenderTimeout = timeout,
            ImageCodec = new SlowFallbackCodec()
        };

        OfficeImageExportTimeoutException exception = Assert.Throws<OfficeImageExportTimeoutException>(() =>
            HtmlConversionDocument.Parse(html).ToImage(options.WithFormat(OfficeImageExportFormat.Png)));

        Assert.Equal(timeout, exception.Timeout);
    }

    [Fact]
    public void HtmlImages_SvgPaintServersStayNativeAcrossPngSvgAndSearchablePdf() {
        const string svgSource = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 40 20'><defs>"
            + "<linearGradient id='linear' gradientUnits='userSpaceOnUse' spreadMethod='repeat' x1='0' y1='0' x2='12.5%' y2='0'><stop offset='0' stop-color='red'/><stop offset='1' stop-color='blue'/></linearGradient>"
            + "<radialGradient id='radial' gradientUnits='userSpaceOnUse' gradientTransform='matrix(.5 0 0 1 15 0)' cx='30' cy='10' r='8' fx='28' fy='10'><stop offset='0' stop-color='white'/><stop offset='1' stop-color='navy'/></radialGradient>"
            + "</defs><rect width='10' height='20' fill='url(#linear)'/><rect x='10' width='10' height='20' fill='url(#linear)'/><rect x='20' width='20' height='20' fill='url(#radial)'/></svg>";
        string data = Convert.ToBase64String(Encoding.UTF8.GetBytes(svgSource));
        string html = "<body style='margin:0'><img id='paint-server' src='data:image/svg+xml;base64," + data
            + "' style='display:block;width:80px;height:40px'><div style='font-size:6px;line-height:8px'>SvgPdfX</div></body>";
        var options = new HtmlRenderOptions {
            Mode = HtmlRenderMode.Continuous,
            ViewportWidth = 90D,
            ViewportHeight = 55D,
            Margins = HtmlRenderMargins.All(0D),
            BackgroundColor = OfficeColor.Transparent
        };

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html), options);
        HtmlRenderDrawing visual = Assert.Single(rendered.Pages[0].Visuals.OfType<HtmlRenderDrawing>(), item => item.Source == "img#paint-server");
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(rendered.Pages[0].CreateDrawing());
        string exportedSvg = Encoding.UTF8.GetString(HtmlConversionDocument.Parse(html).ToImage(options.WithFormat(OfficeImageExportFormat.Svg)).Bytes);
        HtmlPdfExportOptions pdfOptions = new HtmlPdfExportOptions();
        pdfOptions = new HtmlPdfExportOptions {
            Mode = HtmlRenderMode.Paged,
            PageSize = new OfficePageSize(global::OfficeIMO.OfficeLength.Inches(90D / HtmlRenderOptions.CssPixelsPerInch), global::OfficeIMO.OfficeLength.Inches(55D / HtmlRenderOptions.CssPixelsPerInch)),
            HonorCssPageRules = false,
            Margins = HtmlRenderMargins.All(0D),
            BackgroundColor = OfficeColor.Transparent
        };
        byte[] pdf = (OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToPdf(pdfOptions)).ToBytes();
        string pdfText = string.Concat(PdfCore.PdfDocument.Load(new System.IO.MemoryStream(pdf)).ExtractText().Where(character => !char.IsWhiteSpace(character)));

        OfficeDrawingShape[] shapes = DrawingTestTraversal.Elements(visual.Drawing).OfType<OfficeDrawingShape>().ToArray();
        Assert.Equal(3, shapes.Length);
        OfficeLinearGradient first = Assert.IsType<OfficeLinearGradient>(shapes[0].Shape.FillGradient);
        OfficeLinearGradient second = Assert.IsType<OfficeLinearGradient>(shapes[1].Shape.FillGradient);
        Assert.Equal(0D, first.StartX, 8);
        Assert.Equal(1D, first.EndX, 8);
        Assert.Equal(0D, second.StartX, 8);
        Assert.Equal(1D, second.EndX, 8);
        Assert.True(first.Stops.Count > 2);
        Assert.True(second.Stops.Count > 2);
        OfficeRadialGradient radial = Assert.IsType<OfficeRadialGradient>(shapes[2].Shape.FillRadialGradient);
        Assert.Equal(0.2D, radial.EndRadiusX);
        Assert.Equal(0.4D, radial.EndRadiusY);
        OfficeColor repeatStart = raster.GetPixel(3, 20);
        OfficeColor repeatEnd = raster.GetPixel(37, 20);
        Assert.True(repeatStart.R > repeatStart.B, $"Expected the repeated gradient start to be red-dominant, got {repeatStart}.");
        Assert.True(repeatEnd.B > repeatEnd.R, $"Expected the repeated gradient end to be blue-dominant, got {repeatEnd}.");
        Assert.Contains("<linearGradient", exportedSvg, StringComparison.Ordinal);
        Assert.Contains("<radialGradient", exportedSvg, StringComparison.Ordinal);
        Assert.DoesNotContain("data:image/svg+xml", exportedSvg, StringComparison.Ordinal);
        Assert.Contains("SvgPdfX", pdfText, StringComparison.Ordinal);
        Assert.Contains("/Shading", PdfSyntaxText.Read(pdf), StringComparison.Ordinal);
        Assert.Empty(PdfCore.PdfImageExtractor.ExtractImages(pdf));
        Assert.DoesNotContain(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.SvgContentUnsupported);
        Assert.DoesNotContain(OfficeIMO.Html.HtmlConversionDocument.Parse(html).ConvertToPdfWithEvidence(pdfOptions).Report.Warnings, warning => warning.Severity == OfficeDiagnosticSeverity.Error);
    }

    [Fact]
    public void HtmlImages_SvgPartiallyVisibleTextIsClippedWithoutAnUnsupportedDiagnostic() {
        const string svgSource = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 20 20'><rect width='20' height='20' fill='lime'/><text x='1' y='10'>Pending</text></svg>";
        string data = Convert.ToBase64String(Encoding.UTF8.GetBytes(svgSource));
        string html = "<img id='partial-svg' src='data:image/svg+xml;base64," + data + "'>";

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html), new HtmlRenderOptions {
            Mode = HtmlRenderMode.Continuous,
            ViewportWidth = 40D,
            ViewportHeight = 40D,
            Margins = HtmlRenderMargins.All(0D)
        });

        Assert.Single(rendered.Pages[0].Visuals.OfType<HtmlRenderDrawing>());
        Assert.DoesNotContain(rendered.Diagnostics, item => item.Code == HtmlRenderDiagnosticCodes.SvgContentUnsupported);
        Assert.Contains(HtmlRenderDiagnosticCodes.SvgContentUnsupported, HtmlRenderDiagnosticCodes.All);
        Assert.True(HtmlDiagnosticCatalog.TryGet(HtmlRenderDiagnosticCodes.SvgContentUnsupported, out _));
    }

    [Fact]
    public void HtmlImages_ContainAndPositionFlowThroughPngSvgAndSearchablePdf() {
        string data = Convert.ToBase64String(PdfPngTestImages.CreateRgbPng(20, 10));
        string html = $"<img id='contained' src='data:image/png;base64,{data}' alt='contained image' style='display:block;width:40px;height:40px;object-fit:contain;object-position:right bottom'>"
            + "<div style='font-size:6px;line-height:8px'>ImagePdf</div>";
        var options = new HtmlRenderOptions {
            Mode = HtmlRenderMode.Continuous,
            ViewportWidth = 60D,
            ViewportHeight = 55D,
            Margins = HtmlRenderMargins.All(0D),
            BackgroundColor = OfficeColor.Transparent
        };

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html), options);
        HtmlRenderImage image = Assert.Single(rendered.Pages[0].Visuals.OfType<HtmlRenderImage>());
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(rendered.Pages[0].CreateDrawing());
        string svg = Encoding.UTF8.GetString(HtmlConversionDocument.Parse(html).ToImage(options.WithFormat(OfficeImageExportFormat.Svg)).Bytes);
        HtmlPdfExportOptions pdfOptions = new HtmlPdfExportOptions();
        pdfOptions = new HtmlPdfExportOptions {
            Mode = HtmlRenderMode.Paged,
            PageSize = new OfficePageSize(global::OfficeIMO.OfficeLength.Inches(60D / HtmlRenderOptions.CssPixelsPerInch), global::OfficeIMO.OfficeLength.Inches(55D / HtmlRenderOptions.CssPixelsPerInch)),
            HonorCssPageRules = false,
            Margins = HtmlRenderMargins.All(0D),
            BackgroundColor = OfficeColor.Transparent
        };
        byte[] pdf = (OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToPdf(pdfOptions)).ToBytes();
        string pdfText = string.Concat(PdfCore.PdfDocument.Load(new System.IO.MemoryStream(pdf)).ExtractText().Where(character => !char.IsWhiteSpace(character)));

        Assert.Equal(0D, image.X, 3);
        Assert.Equal(20D, image.Y, 3);
        Assert.Equal(40D, image.Width, 3);
        Assert.Equal(20D, image.Height, 3);
        Assert.False(image.SourceCrop.HasCrop);
        Assert.Equal(OfficeColor.Transparent, raster.GetPixel(20, 10));
        Assert.True(raster.GetPixel(20, 30).A > 0);
        OfficeRasterImage svgRaster = RasterizeHtmlImageSvg(svg);
        Assert.Equal(OfficeColor.Transparent, svgRaster.GetPixel(20, 10));
        Assert.True(svgRaster.GetPixel(20, 30).A > 0);
        Assert.Equal(OfficeColor.Transparent, svgRaster.GetPixel(45, 30));
        Assert.True(OfficePngReader.TryDecode(HtmlConversionDocument.Parse(html).ToImage(options).Bytes, out OfficeRasterImage? pngRaster));
        Assert.Equal(OfficeColor.Transparent, pngRaster!.GetPixel(20, 10));
        Assert.True(pngRaster.GetPixel(20, 30).A > 0);
        Assert.Equal(OfficeColor.Transparent, pngRaster.GetPixel(45, 30));
        Assert.Contains("ImagePdf", pdfText, StringComparison.Ordinal);
        Assert.Contains(PdfCore.PdfImageExtractor.ExtractImages(pdf), extracted => extracted.IsImageFile && extracted.ContentType == "image/png");
        Assert.DoesNotContain(OfficeIMO.Html.HtmlConversionDocument.Parse(html).ConvertToPdfWithEvidence(pdfOptions).Report.Warnings, warning => warning.Severity == OfficeDiagnosticSeverity.Error);
    }

    [Fact]
    public void HtmlImages_CoverUsesPositionedSourceCropAcrossSharedScene() {
        string data = Convert.ToBase64String(PdfPngTestImages.CreateRgbPng(20, 10));
        string html = $"<img id='covered' src='data:image/png;base64,{data}' style='display:block;width:40px;height:40px;object-fit:cover;object-position:right center'>";
        var options = new HtmlRenderOptions {
            Mode = HtmlRenderMode.Continuous,
            ViewportWidth = 50D,
            ViewportHeight = 45D,
            Margins = HtmlRenderMargins.All(0D),
            BackgroundColor = OfficeColor.Transparent
        };

        HtmlRenderImage image = Assert.Single(HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html), options).Pages[0].Visuals.OfType<HtmlRenderImage>());
        string svg = Encoding.UTF8.GetString(HtmlConversionDocument.Parse(html).ToImage(options.WithFormat(OfficeImageExportFormat.Svg)).Bytes);

        Assert.Equal(0D, image.X, 3);
        Assert.Equal(0D, image.Y, 3);
        Assert.Equal(40D, image.Width, 3);
        Assert.Equal(40D, image.Height, 3);
        Assert.Equal(0.5D, image.SourceCrop.Left, 3);
        Assert.Equal(0D, image.SourceCrop.Top, 3);
        Assert.Equal(0D, image.SourceCrop.Right, 3);
        Assert.Equal(0D, image.SourceCrop.Bottom, 3);
        Assert.Contains("clipPath", svg, StringComparison.Ordinal);
    }

    [Fact]
    public void HtmlImages_SvgCoverPreservesPositionedSourceCropAcrossSharedScene() {
        const string svgSource = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 20 10'><rect width='10' height='10' fill='red'/><rect x='10' width='10' height='10' fill='blue'/></svg>";
        string data = Convert.ToBase64String(Encoding.UTF8.GetBytes(svgSource));
        string html = "<img id='covered-svg' src='data:image/svg+xml;base64," + data + "' style='display:block;width:10px;height:10px;object-fit:cover;object-position:right center'>";
        var options = new HtmlRenderOptions {
            Mode = HtmlRenderMode.Continuous,
            ViewportWidth = 12D,
            ViewportHeight = 12D,
            Margins = HtmlRenderMargins.All(0D),
            BackgroundColor = OfficeColor.Transparent
        };

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html), options);
        IReadOnlyList<HtmlRenderVisual> visuals = EnumerateRenderVisuals(rendered.Pages[0].Visuals).ToList();
        HtmlRenderClipGroup clip = Assert.Single(visuals.OfType<HtmlRenderClipGroup>(), item => item.Source == "img#covered-svg:object-fit-clip");
        HtmlRenderDrawing drawing = Assert.Single(clip.Visuals.OfType<HtmlRenderDrawing>());
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(rendered.Pages[0].CreateDrawing());

        Assert.Equal(10D, clip.Width, 3);
        Assert.Equal(20D, drawing.Width, 3);
        Assert.Equal(-10D, drawing.X, 3);
        Assert.Equal(OfficeColor.Blue, raster.GetPixel(5, 5));
    }

    [Theory]
    [InlineData("image/gif")]
    [InlineData("image/bmp")]
    public void HtmlPdf_DirectRenderer_ConvertsDependencyFreeRasterFormatsToPng(string contentType) {
        byte[] bytes = contentType == "image/gif"
            ? Convert.FromBase64String("R0lGODlhAQABAJAAAAAAAP///ywAAAAAAQABAAACAkwBADs=")
            : CreateSinglePixelBmp(0x12, 0x34, 0x56);
        string html = "<img src='data:" + contentType + ";base64," + Convert.ToBase64String(bytes) + "' style='width:10px;height:10px'>";

        byte[] pdf = (OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToPdf(new HtmlPdfExportOptions())).ToBytes();
        IReadOnlyList<PdfCore.PdfExtractedImage> images = PdfCore.PdfImageExtractor.ExtractImages(pdf);

        Assert.Contains(images, image => image.IsImageFile && image.ContentType == "image/png");
    }

    private static byte[] CreateSinglePixelBmp(byte red, byte green, byte blue) {
        var bytes = new byte[58];
        bytes[0] = (byte)'B';
        bytes[1] = (byte)'M';
        BitConverter.GetBytes(bytes.Length).CopyTo(bytes, 2);
        BitConverter.GetBytes(54).CopyTo(bytes, 10);
        BitConverter.GetBytes(40).CopyTo(bytes, 14);
        BitConverter.GetBytes(1).CopyTo(bytes, 18);
        BitConverter.GetBytes(1).CopyTo(bytes, 22);
        BitConverter.GetBytes((short)1).CopyTo(bytes, 26);
        BitConverter.GetBytes((short)24).CopyTo(bytes, 28);
        BitConverter.GetBytes(4).CopyTo(bytes, 34);
        bytes[54] = blue;
        bytes[55] = green;
        bytes[56] = red;
        return bytes;
    }

    [Fact]
    public void HtmlImages_NoneScaleDownAspectRatioAndConstraintsUseIntrinsicGeometry() {
        string data = Convert.ToBase64String(PdfPngTestImages.CreateRgbPng(20, 10));
        string html = $"<img id='none-fit' src='data:image/png;base64,{data}' style='display:block;width:40px;height:40px;object-fit:none;object-position:right bottom'>"
            + $"<img id='scaled-down' src='data:image/png;base64,{data}' style='display:block;width:10px;height:10px;object-fit:scale-down'>"
            + $"<img id='square-ratio' src='data:image/png;base64,{data}' style='display:block;width:30px;aspect-ratio:1/1;object-fit:fill'>"
            + $"<img id='max-size' src='data:image/png;base64,{data}' style='display:block;width:100px;max-width:40px'>"
            + $"<img id='edge-offset' src='data:image/png;base64,{data}' style='display:block;width:40px;height:40px;object-fit:none;object-position:right 5px bottom 4px'>"
            + $"<img id='border-box-image' src='data:image/png;base64,{data}' style='display:block;box-sizing:border-box;width:40px;height:40px;padding:5px;border:2px solid black'>";

        List<HtmlRenderImage> images = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html), new HtmlRenderOptions {
            Mode = HtmlRenderMode.Continuous,
            ViewportWidth = 120D,
            ViewportHeight = 190D,
            Margins = HtmlRenderMargins.All(0D),
            BackgroundColor = OfficeColor.Transparent
        }).Pages[0].Visuals.OfType<HtmlRenderImage>().ToList();
        HtmlRenderImage none = Assert.Single(images, image => image.Source == "img#none-fit");
        HtmlRenderImage scaleDown = Assert.Single(images, image => image.Source == "img#scaled-down");
        HtmlRenderImage square = Assert.Single(images, image => image.Source == "img#square-ratio");
        HtmlRenderImage constrained = Assert.Single(images, image => image.Source == "img#max-size");
        HtmlRenderImage edgeOffset = Assert.Single(images, image => image.Source == "img#edge-offset");
        HtmlRenderImage borderBox = Assert.Single(images, image => image.Source == "img#border-box-image");

        Assert.Equal((20D, 30D, 20D, 10D), (none.X, none.Y, none.Width, none.Height));
        Assert.Equal((0D, 42.5D, 10D, 5D), (scaleDown.X, scaleDown.Y, scaleDown.Width, scaleDown.Height));
        Assert.Equal((0D, 50D, 30D, 30D), (square.X, square.Y, square.Width, square.Height));
        Assert.Equal((0D, 80D, 40D, 20D), (constrained.X, constrained.Y, constrained.Width, constrained.Height));
        Assert.Equal((15D, 126D, 20D, 10D), (edgeOffset.X, edgeOffset.Y, edgeOffset.Width, edgeOffset.Height));
        Assert.Equal((7D, 147D, 26D, 26D), (borderBox.X, borderBox.Y, borderBox.Width, borderBox.Height));
    }

    [Fact]
    public void HtmlImages_ObjectPositionResolvesContainerUnitsAgainstTheActiveQueryContainer() {
        string data = Convert.ToBase64String(PdfPngTestImages.CreateRgbPng(20, 10));
        string html = $"<div style='container-type:size;width:200px;height:120px'>"
            + $"<img id='positioned' src='data:image/png;base64,{data}' style='display:block;width:100px;height:100px;object-fit:none;object-position:10cqw 10cqh'>"
            + "</div>";

        HtmlRenderImage image = Assert.Single(HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html), new HtmlRenderOptions {
            Mode = HtmlRenderMode.Continuous,
            ViewportWidth = 1000D,
            ViewportHeight = 800D,
            Margins = HtmlRenderMargins.All(0D)
        }).Pages[0].Visuals.OfType<HtmlRenderImage>(), visual => visual.Source == "img#positioned");

        Assert.Equal(20D, image.X, 3);
        Assert.Equal(12D, image.Y, 3);
    }

    [Fact]
    public void HtmlImages_IntrinsicSizingFeedsFlexAndFloatPlanning() {
        string data = Convert.ToBase64String(PdfPngTestImages.CreateRgbPng(20, 10));
        string html = $"<div style='display:flex;width:100px'><img id='flex-image' src='data:image/png;base64,{data}'><div id='flex-after' style='width:20px;height:10px;background:#0000ff'></div></div>"
            + $"<div style='display:flex;width:100px'><img id='flex-constrained' src='data:image/png;base64,{data}' style='width:100px;max-width:40px'><div id='flex-constrained-after' style='width:20px;height:10px;background:#00ff00'></div></div>"
            + $"<div style='width:100px;font-size:8px;line-height:10px'><img id='float-image' src='data:image/png;base64,{data}' style='float:left'><span>FloatText</span></div>";

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html), new HtmlRenderOptions {
            Mode = HtmlRenderMode.Continuous,
            ViewportWidth = 120D,
            ViewportHeight = 40D,
            Margins = HtmlRenderMargins.All(0D)
        });
        HtmlRenderImage flexImage = Assert.Single(rendered.Pages[0].Visuals.OfType<HtmlRenderImage>(), image => image.Source == "img#flex-image");
        HtmlRenderShape flexAfter = Assert.Single(rendered.Pages[0].Visuals.OfType<HtmlRenderShape>(), shape => shape.Source == "div#flex-after");
        HtmlRenderImage flexConstrained = Assert.Single(rendered.Pages[0].Visuals.OfType<HtmlRenderImage>(), image => image.Source == "img#flex-constrained");
        HtmlRenderShape flexConstrainedAfter = Assert.Single(rendered.Pages[0].Visuals.OfType<HtmlRenderShape>(), shape => shape.Source == "div#flex-constrained-after");
        HtmlRenderImage floatImage = Assert.Single(rendered.Pages[0].Visuals.OfType<HtmlRenderImage>(), image => image.Source == "img#float-image");
        HtmlRenderText floatText = Assert.Single(rendered.Pages[0].Visuals.OfType<HtmlRenderText>(), text => text.Text == "FloatText");

        Assert.Equal(20D, flexImage.Width, 3);
        Assert.Equal(20D, flexAfter.X, 3);
        Assert.Equal(40D, flexConstrained.Width, 3);
        Assert.Equal(40D, flexConstrainedAfter.X, 3);
        Assert.Equal(20D, floatImage.Width, 3);
        Assert.Equal(20D, floatText.X, 3);
    }

    [Fact]
    public void HtmlImages_OrientedTiffPremeasurementMatchesRenderedGeometryAcrossLayoutOwners() {
        byte[] tiff = CreateHtmlTiffWithOrientation(20, 10, 6);
        string data = Convert.ToBase64String(tiff);
        string source = "data:image/tiff;base64," + data;
        string referenceSource = "data:image/png;base64," + Convert.ToBase64String(PdfPngTestImages.CreateRgbPng(10, 20));
        string html = $"<div style='display:flex;width:100px'><img id='flex-tiff' src='{source}'><div id='flex-after' style='width:10px;height:10px;background:blue'></div></div>"
            + $"<div style='display:flex;width:100px'><img id='raw-tiff' src='{source}' style='image-orientation:none'><div id='raw-after' style='width:10px;height:10px;background:blue'></div></div>"
            + $"<div style='display:grid;grid-template-columns:max-content 10px;width:100px'><img id='grid-tiff' src='{source}'><div id='grid-after' style='height:10px;background:blue'></div></div>"
            + $"<table style='border-collapse:collapse;width:20px;margin:0'><tr><td style='padding:0'><img id='table-tiff' src='{source}'></td><td style='padding:0'><div id='table-after' style='width:10px;height:10px;background:blue'></div></td></tr></table>"
            + $"<table style='border-collapse:collapse;width:20px;margin:0'><tr><td style='padding:0'><img id='table-reference' src='{referenceSource}'></td><td style='padding:0'><div id='table-reference-after' style='width:10px;height:10px;background:blue'></div></td></tr></table>"
            + $"<div style='width:100px;font-size:8px;line-height:10px'><img id='float-tiff' src='{source}' style='float:left'><span>TiffFloatText</span></div>";

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html), new HtmlRenderOptions {
            Mode = HtmlRenderMode.Continuous,
            ViewportWidth = 120D,
            ViewportHeight = 100D,
            Margins = HtmlRenderMargins.All(0D)
        });
        IReadOnlyList<HtmlRenderVisual> visuals = rendered.Pages[0].Visuals;
        HtmlRenderImage flex = Assert.Single(visuals.OfType<HtmlRenderImage>(), image => image.Source == "img#flex-tiff");
        HtmlRenderImage raw = Assert.Single(visuals.OfType<HtmlRenderImage>(), image => image.Source == "img#raw-tiff");
        HtmlRenderImage grid = Assert.Single(visuals.OfType<HtmlRenderImage>(), image => image.Source == "img#grid-tiff");
        HtmlRenderImage table = Assert.Single(visuals.OfType<HtmlRenderImage>(), image => image.Source == "img#table-tiff");
        HtmlRenderImage tableReference = Assert.Single(visuals.OfType<HtmlRenderImage>(), image => image.Source == "img#table-reference");
        HtmlRenderImage floated = Assert.Single(visuals.OfType<HtmlRenderImage>(), image => image.Source == "img#float-tiff");

        Assert.All(new[] { flex, grid, table, floated }, image => {
            Assert.Equal(10D, image.Width, 3);
            Assert.Equal(20D, image.Height, 3);
        });
        Assert.Equal(20D, raw.Width, 3);
        Assert.Equal(10D, raw.Height, 3);
        Assert.Equal(10D, Assert.Single(visuals.OfType<HtmlRenderShape>(), shape => shape.Source == "div#flex-after").X, 3);
        Assert.Equal(20D, Assert.Single(visuals.OfType<HtmlRenderShape>(), shape => shape.Source == "div#raw-after").X, 3);
        Assert.Equal(10D, Assert.Single(visuals.OfType<HtmlRenderShape>(), shape => shape.Source == "div#grid-after").X, 3);
        HtmlRenderShape tableAfter = Assert.Single(visuals.OfType<HtmlRenderShape>(), shape => shape.Source == "div#table-after");
        HtmlRenderShape tableReferenceAfter = Assert.Single(visuals.OfType<HtmlRenderShape>(), shape => shape.Source == "div#table-reference-after");
        Assert.Equal(tableReferenceAfter.X - tableReference.X, tableAfter.X - table.X, 3);
        Assert.Equal(10D, Assert.Single(visuals.OfType<HtmlRenderText>(), text => text.Text == "TiffFloatText").X, 3);
    }

    [Fact]
    public void HtmlImages_NormalInlineBoxesWrapAndParticipateInBaselineAcrossBackends() {
        string data = Convert.ToBase64String(PdfPngTestImages.CreateRgbPng(20, 10));
        string html = $"<p id='inline-line' style='width:60px;margin:0;font-size:10px;line-height:12px'>Before<a href='https://example.com/image'><img id='inline-image' src='data:image/png;base64,{data}' alt='inline image' style='width:18px;height:14px;margin:0 2px;border:1px solid #0000ff;border-radius:4px;object-fit:cover'></a>After</p>";
        var options = new HtmlRenderOptions {
            Mode = HtmlRenderMode.Continuous,
            ViewportWidth = 65D,
            ViewportHeight = 45D,
            Margins = HtmlRenderMargins.All(0D),
            BackgroundColor = OfficeColor.Transparent
        };

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html), options);
        IReadOnlyList<HtmlRenderVisual> flattened = EnumerateRenderVisuals(rendered.Pages[0].Visuals).ToList();
        HtmlRenderPathClipGroup clip = Assert.Single(flattened.OfType<HtmlRenderPathClipGroup>(), group => group.Source == "img#inline-image:content-clip");
        HtmlRenderImage image = Assert.Single(flattened.OfType<HtmlRenderImage>(), visual => visual.Source == "img#inline-image");
        HtmlRenderText before = Assert.Single(flattened.OfType<HtmlRenderText>(), text => text.Text == "Before");
        HtmlRenderText after = Assert.Single(flattened.OfType<HtmlRenderText>(), text => text.Text == "After");
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(rendered.Pages[0].CreateDrawing());
        string svg = Encoding.UTF8.GetString(HtmlConversionDocument.Parse(html).ToImage(options.WithFormat(OfficeImageExportFormat.Svg)).Bytes);
        HtmlPdfExportOptions pdfOptions = new HtmlPdfExportOptions();
        pdfOptions = new HtmlPdfExportOptions {
            Mode = HtmlRenderMode.Paged,
            PageSize = new OfficePageSize(global::OfficeIMO.OfficeLength.Inches(65D / HtmlRenderOptions.CssPixelsPerInch), global::OfficeIMO.OfficeLength.Inches(45D / HtmlRenderOptions.CssPixelsPerInch)),
            HonorCssPageRules = false,
            Margins = HtmlRenderMargins.All(0D),
            BackgroundColor = OfficeColor.Transparent
        };
        byte[] pdf = (OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToPdf(pdfOptions)).ToBytes();
        string pdfText = string.Concat(PdfCore.PdfDocument.Load(new System.IO.MemoryStream(pdf)).ExtractText().Where(character => !char.IsWhiteSpace(character)));

        Assert.Equal(18D, clip.Width, 3);
        Assert.Equal(14D, clip.Height, 3);
        Assert.Equal(18D, image.Width, 3);
        Assert.Equal(14D, image.Height, 3);
        Assert.True(image.SourceCrop.Left > 0D);
        Assert.True(image.SourceCrop.Right > 0D);
        Assert.Equal("https://example.com/image", image.LinkUri);
        Assert.True(image.X > before.X);
        Assert.True(image.Y < before.Y);
        Assert.True(after.Y > before.Y);
        Assert.True(raster.GetPixel((int)Math.Round(image.X + image.Width / 2D), (int)Math.Round(image.Y + image.Height / 2D)).A > 0);
        OfficeRasterImage svgRaster = RasterizeHtmlImageSvg(svg);
        Assert.True(svgRaster.GetPixel((int)Math.Round(image.X + image.Width / 2D), (int)Math.Round(image.Y + image.Height / 2D)).A > 0);
        Assert.Equal(OfficeColor.Transparent, svgRaster.GetPixel((int)Math.Round(image.X + image.Width / 2D), (int)Math.Round(after.Y + after.Height / 2D)));
        Assert.True(OfficePngReader.TryDecode(HtmlConversionDocument.Parse(html).ToImage(options).Bytes, out OfficeRasterImage? pngRaster));
        Assert.True(pngRaster!.GetPixel((int)Math.Round(image.X + image.Width / 2D), (int)Math.Round(image.Y + image.Height / 2D)).A > 0);
        Assert.Equal(OfficeColor.Transparent, pngRaster.GetPixel((int)Math.Round(image.X + image.Width / 2D), (int)Math.Round(after.Y + after.Height / 2D)));
        Assert.Contains("Before", pdfText, StringComparison.Ordinal);
        Assert.Contains("After", pdfText, StringComparison.Ordinal);
        Assert.Single(PdfCore.PdfDocumentReadResult.Load(pdf).GetLinksByUri("https://example.com/image"));
        Assert.Contains(PdfCore.PdfImageExtractor.ExtractImages(pdf), extracted => extracted.IsImageFile && extracted.ContentType == "image/png");
        Assert.DoesNotContain(OfficeIMO.Html.HtmlConversionDocument.Parse(html).ConvertToPdfWithEvidence(pdfOptions).Report.Warnings, warning => warning.Severity == OfficeDiagnosticSeverity.Error);
    }

    [Fact]
    public void HtmlImages_OversizedRasterContinuesThroughClippedPageFragments() {
        string data = Convert.ToBase64String(PdfPngTestImages.CreateRgbPng(255, 0, 0));
        string html = "<html style='margin:0'><body style='margin:0'><img id='tall' src='data:image/png;base64," + data
            + "' style='display:block;width:40px;height:90px'></body></html>";
        var options = new HtmlRenderOptions {
            Mode = HtmlRenderMode.Paged,
            PageSize = new OfficePageSize(global::OfficeIMO.OfficeLength.Inches(40D / HtmlRenderOptions.CssPixelsPerInch), global::OfficeIMO.OfficeLength.Inches(40D / HtmlRenderOptions.CssPixelsPerInch)),
            HonorCssPageRules = false,
            Margins = HtmlRenderMargins.All(0D),
            BackgroundColor = OfficeColor.Transparent
        };

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html), options);
        IReadOnlyList<OfficeImageExportResult> pngPages = HtmlConversionDocument.Parse(html).ToImages(options.WithFormat(OfficeImageExportFormat.Png));
        IReadOnlyList<OfficeImageExportResult> svgPages = HtmlConversionDocument.Parse(html).ToImages(options.WithFormat(OfficeImageExportFormat.Svg));
        HtmlPdfExportOptions pdfOptions = new HtmlPdfExportOptions();
        pdfOptions = new HtmlPdfExportOptions(options);
        byte[] pdf = (OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToPdf(pdfOptions)).ToBytes();

        Assert.Equal(3, rendered.Pages.Count);
        Assert.All(rendered.Pages, page => {
            HtmlRenderClipGroup fragment = Assert.Single(page.Visuals.OfType<HtmlRenderClipGroup>(), group => group.Source == "img#tall");
            Assert.Single(fragment.Visuals.OfType<HtmlRenderImage>(), image => image.Source == "img#tall");
        });
        Assert.Equal(3, pngPages.Count);
        Assert.Equal(3, svgPages.Count);
        for (int index = 0; index < 3; index++) {
            Assert.True(OfficePngReader.TryDecode(pngPages[index].Bytes, out OfficeRasterImage? raster));
            Assert.True(raster!.GetPixel(20, index < 2 ? 20 : 5).R > 240);
            string svg = Encoding.UTF8.GetString(svgPages[index].Bytes);
            OfficeRasterImage svgRaster = RasterizeHtmlImageSvg(svg);
            Assert.Equal(40, svgRaster.Width);
            Assert.Equal(40, svgRaster.Height);
            Assert.True(svgRaster.GetPixel(20, index < 2 ? 20 : 5).R > 240);
            if (index == 2) Assert.Equal(OfficeColor.Transparent, svgRaster.GetPixel(20, 20));
        }
        Assert.Equal(3, PdfCore.PdfInspector.Inspect(pdf).PageCount);
        Assert.DoesNotContain(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.VisualFragmentUnsupported);
        Assert.DoesNotContain(OfficeIMO.Html.HtmlConversionDocument.Parse(html).ConvertToPdfWithEvidence(pdfOptions).Report.Warnings, warning => warning.Severity == OfficeDiagnosticSeverity.Error);
    }

    [Fact]
    public void HtmlImages_OversizedSvgContinuesAsVectorsThroughClippedPageFragments() {
        const string svgSource = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 40 90'><rect width='40' height='90' fill='red'/></svg>";
        string data = Convert.ToBase64String(Encoding.UTF8.GetBytes(svgSource));
        string html = "<html style='margin:0'><body style='margin:0'><img id='tall-vector' src='data:image/svg+xml;base64," + data
            + "' style='display:block;width:40px;height:90px'></body></html>";
        var options = new HtmlRenderOptions {
            Mode = HtmlRenderMode.Paged,
            PageSize = new OfficePageSize(global::OfficeIMO.OfficeLength.Inches(40D / HtmlRenderOptions.CssPixelsPerInch), global::OfficeIMO.OfficeLength.Inches(40D / HtmlRenderOptions.CssPixelsPerInch)),
            HonorCssPageRules = false,
            Margins = HtmlRenderMargins.All(0D),
            BackgroundColor = OfficeColor.Transparent
        };

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html), options);
        IReadOnlyList<OfficeImageExportResult> pngPages = HtmlConversionDocument.Parse(html).ToImages(options.WithFormat(OfficeImageExportFormat.Png));
        IReadOnlyList<OfficeImageExportResult> svgPages = HtmlConversionDocument.Parse(html).ToImages(options.WithFormat(OfficeImageExportFormat.Svg));
        HtmlPdfExportOptions pdfOptions = new HtmlPdfExportOptions();
        pdfOptions = new HtmlPdfExportOptions(options);
        byte[] pdf = (OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToPdf(pdfOptions)).ToBytes();

        Assert.Equal(3, rendered.Pages.Count);
        Assert.All(rendered.Pages, page => {
            HtmlRenderClipGroup fragment = Assert.Single(page.Visuals.OfType<HtmlRenderClipGroup>(), group => group.Source == "img#tall-vector");
            Assert.Single(fragment.Visuals.OfType<HtmlRenderDrawing>(), image => image.Source == "img#tall-vector");
        });
        for (int index = 0; index < 3; index++) {
            Assert.True(OfficePngReader.TryDecode(pngPages[index].Bytes, out OfficeRasterImage? raster));
            Assert.True(raster!.GetPixel(20, index < 2 ? 20 : 5).R > 240);
            string svg = Encoding.UTF8.GetString(svgPages[index].Bytes);
            Assert.Contains("<clipPath", svg, StringComparison.Ordinal);
            Assert.Contains("<rect", svg, StringComparison.Ordinal);
            Assert.DoesNotContain("data:image/svg+xml", svg, StringComparison.Ordinal);
        }
        Assert.Equal(3, PdfCore.PdfInspector.Inspect(pdf).PageCount);
        Assert.Empty(PdfCore.PdfImageExtractor.ExtractImages(pdf));
        Assert.DoesNotContain(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.VisualFragmentUnsupported);
        Assert.DoesNotContain(OfficeIMO.Html.HtmlConversionDocument.Parse(html).ConvertToPdfWithEvidence(pdfOptions).Report.Warnings, warning => warning.Severity == OfficeDiagnosticSeverity.Error);
    }

    [Fact]
    public void HtmlImages_OversizedRoundedImageRetainsItsAuthoredPathClipAcrossFragments() {
        string data = Convert.ToBase64String(PdfPngTestImages.CreateRgbPng(255, 0, 0));
        string html = "<html style='margin:0'><body style='margin:0'><img id='rounded-tall' src='data:image/png;base64," + data
            + "' style='display:block;width:40px;height:90px;border-radius:8px'></body></html>";
        var options = new HtmlRenderOptions {
            Mode = HtmlRenderMode.Paged,
            PageSize = new OfficePageSize(global::OfficeIMO.OfficeLength.Inches(40D / HtmlRenderOptions.CssPixelsPerInch), global::OfficeIMO.OfficeLength.Inches(40D / HtmlRenderOptions.CssPixelsPerInch)),
            HonorCssPageRules = false,
            Margins = HtmlRenderMargins.All(0D),
            BackgroundColor = OfficeColor.Transparent
        };

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html), options);
        IReadOnlyList<OfficeImageExportResult> pngPages = HtmlConversionDocument.Parse(html).ToImages(options.WithFormat(OfficeImageExportFormat.Png));
        IReadOnlyList<OfficeImageExportResult> svgPages = HtmlConversionDocument.Parse(html).ToImages(options.WithFormat(OfficeImageExportFormat.Svg));

        Assert.Equal(3, rendered.Pages.Count);
        Assert.All(rendered.Pages, page => {
            HtmlRenderClipGroup fragment = Assert.Single(page.Visuals.OfType<HtmlRenderClipGroup>(), group => group.Source == "img#rounded-tall:content-clip");
            Assert.Single(fragment.Visuals.OfType<HtmlRenderPathClipGroup>());
        });
        for (int index = 0; index < 3; index++) {
            Assert.True(OfficePngReader.TryDecode(pngPages[index].Bytes, out OfficeRasterImage? raster));
            Assert.True(raster!.GetPixel(20, index < 2 ? 20 : 5).R > 240);
            Assert.True(CountBackgroundOccurrences(Encoding.UTF8.GetString(svgPages[index].Bytes), "<clipPath") >= 2);
        }
        Assert.DoesNotContain(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.VisualFragmentUnsupported);
    }

    [Fact]
    public void HtmlImages_InvalidValuesAndRoundedClipUseSharedPathAndCatalogedDiagnostics() {
        string data = Convert.ToBase64String(PdfPngTestImages.CreateRgbPng(20, 10));
        string html = $"<img id='invalid-image' src='data:image/png;base64,{data}' style='display:block;width:30px;height:20px;object-fit:stretch;object-position:sideways;aspect-ratio:0/1'>"
            + $"<img id='rounded-image' src='data:image/png;base64,{data}' style='display:block;width:30px;height:20px;border-radius:8px 2px / 3px 6px'>";

        var options = new HtmlRenderOptions {
            Mode = HtmlRenderMode.Continuous,
            ViewportWidth = 50D,
            ViewportHeight = 45D,
            Margins = HtmlRenderMargins.All(0D),
            BackgroundColor = OfficeColor.Transparent
        };
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html), options);
        HtmlDiagnostic replaced = Assert.Single(rendered.NativeDiagnostics, item => item.Code == HtmlRenderDiagnosticCodes.ReplacedElementValueUnsupported);
        HtmlRenderPathClipGroup rounded = Assert.Single(rendered.Pages[0].Visuals.OfType<HtmlRenderPathClipGroup>(), group => group.Source == "img#rounded-image:content-clip");
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(rendered.Pages[0].CreateDrawing());
        string svg = Encoding.UTF8.GetString(HtmlConversionDocument.Parse(html).ToImage(options.WithFormat(OfficeImageExportFormat.Svg)).Bytes);

        Assert.Equal("img#invalid-image", replaced.Source);
        Assert.Contains("object-fit=stretch", replaced.Detail, StringComparison.Ordinal);
        Assert.Contains("object-position=sideways", replaced.Detail, StringComparison.Ordinal);
        Assert.Contains("aspect-ratio=0/1", replaced.Detail, StringComparison.Ordinal);
        Assert.Equal(OfficeClipPathKind.Path, rounded.ClipPath.Kind);
        Assert.True(rounded.ClipPath.Commands.Count >= 10);
        Assert.Single(rounded.Visuals.OfType<HtmlRenderImage>());
        Assert.Equal(OfficeColor.Transparent, raster.GetPixel(0, 20));
        Assert.True(raster.GetPixel(15, 30).A > 0);
        Assert.Contains("<clipPath", svg, StringComparison.Ordinal);
        Assert.Contains("<path", svg, StringComparison.Ordinal);
        Assert.DoesNotContain(rendered.Diagnostics, item => item.Code == HtmlRenderDiagnosticCodes.BorderRadiusValueUnsupported);
        Assert.Contains(HtmlRenderDiagnosticCodes.ReplacedElementValueUnsupported, HtmlRenderDiagnosticCodes.All);
        Assert.True(HtmlDiagnosticCatalog.TryGet(HtmlRenderDiagnosticCodes.ReplacedElementValueUnsupported, out _));
        Assert.True(HtmlComputedStyleEngine.IsApplicableSupports("(object-fit:cover)"));
        Assert.True(HtmlComputedStyleEngine.IsApplicableSupports("(object-fit:scale-down)"));
        Assert.True(HtmlComputedStyleEngine.IsApplicableSupports("(object-position:right 4px bottom 2px)"));
        Assert.True(HtmlComputedStyleEngine.IsApplicableSupports("(aspect-ratio:auto 16 / 9)"));
        Assert.False(HtmlComputedStyleEngine.IsApplicableSupports("(object-fit:stretch)"));
        Assert.False(HtmlComputedStyleEngine.IsApplicableSupports("(object-position:left right)"));
        Assert.False(HtmlComputedStyleEngine.IsApplicableSupports("(aspect-ratio:0/1)"));
    }

    [Fact]
    public void HtmlImages_RoundedRepeatedBackgroundUsesSharedPathClipAcrossPngSvgAndPdf() {
        string data = Convert.ToBase64String(PdfPngTestImages.CreateRgbPng(4, 4));
        string html = $"<div id='rounded-background' style='width:30px;height:20px;border-radius:10px 2px / 4px 8px;background-image:url(data:image/png;base64,{data});background-size:4px 4px;background-repeat:repeat'></div>";
        var options = new HtmlRenderOptions {
            Mode = HtmlRenderMode.Continuous,
            ViewportWidth = 35D,
            ViewportHeight = 25D,
            Margins = HtmlRenderMargins.All(0D),
            BackgroundColor = OfficeColor.Transparent
        };

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html), options);
        HtmlRenderPathClipGroup group = Assert.Single(rendered.Pages[0].Visuals.OfType<HtmlRenderPathClipGroup>(), item => item.Source == "div#rounded-background:background-image:clip");
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(rendered.Pages[0].CreateDrawing());
        string svg = Encoding.UTF8.GetString(HtmlConversionDocument.Parse(html).ToImage(options.WithFormat(OfficeImageExportFormat.Svg)).Bytes);
        HtmlPdfExportOptions pdfOptions = new HtmlPdfExportOptions();
        pdfOptions = new HtmlPdfExportOptions {
            Mode = HtmlRenderMode.Paged,
            PageSize = new OfficePageSize(global::OfficeIMO.OfficeLength.Inches(35D / HtmlRenderOptions.CssPixelsPerInch), global::OfficeIMO.OfficeLength.Inches(25D / HtmlRenderOptions.CssPixelsPerInch)),
            HonorCssPageRules = false,
            Margins = HtmlRenderMargins.All(0D),
            BackgroundColor = OfficeColor.Transparent
        };
        byte[] pdf = (OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToPdf(pdfOptions)).ToBytes();

        Assert.Equal(OfficeClipPathKind.Path, group.ClipPath.Kind);
        Assert.True(group.ClipPath.Commands.Count >= 10);
        Assert.Single(group.Visuals.OfType<HtmlRenderImagePattern>());
        Assert.Equal(OfficeColor.Transparent, raster.GetPixel(0, 0));
        Assert.True(raster.GetPixel(15, 10).A > 0);
        Assert.Contains("<clipPath", svg, StringComparison.Ordinal);
        Assert.Contains("<path", svg, StringComparison.Ordinal);
        Assert.Contains(PdfCore.PdfImageExtractor.ExtractImages(pdf), image => image.IsImageFile && image.ContentType == "image/png");
        Assert.DoesNotContain(rendered.Diagnostics, item => item.Code == HtmlRenderDiagnosticCodes.BorderRadiusValueUnsupported);
        Assert.DoesNotContain(OfficeIMO.Html.HtmlConversionDocument.Parse(html).ConvertToPdfWithEvidence(pdfOptions).Report.Warnings, warning => warning.Severity == OfficeDiagnosticSeverity.Error);
    }

    private static OfficeRasterImage RasterizeHtmlImageSvg(string svg) {
        Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg), out OfficeDrawing? drawing));
        return OfficeDrawingRasterRenderer.Render(drawing!, background: OfficeColor.Transparent);
    }

    private sealed class SvgFallbackCodec : IOfficeRasterImageCodec {
        public bool TryDecode(byte[] encodedBytes, string? contentType, out OfficeRasterImage? image) {
            if (!string.Equals(contentType, "image/svg+xml", StringComparison.OrdinalIgnoreCase)) {
                image = null;
                return false;
            }
            image = new OfficeRasterImage(10, 4, OfficeColor.Purple);
            return true;
        }
    }

    private static byte[] CreateHtmlExifOrientation(ushort orientation) => new byte[] {
        (byte)'I', (byte)'I', 0x2A, 0x00, 0x08, 0x00, 0x00, 0x00,
        0x01, 0x00,
        0x12, 0x01, 0x03, 0x00, 0x01, 0x00, 0x00, 0x00,
        (byte)orientation, (byte)(orientation >> 8), 0x00, 0x00,
        0x00, 0x00, 0x00, 0x00
    };

    private static byte[] CreateHtmlTiffWithOrientation(int width, int height, ushort orientation) {
        byte[] tiff = OfficeTiffCodec.Encode(new OfficeRasterImage(width, height, OfficeColor.Red));
        bool littleEndian = tiff[0] == (byte)'I';
        int ifdOffset = littleEndian
            ? BitConverter.ToInt32(tiff, 4)
            : (tiff[4] << 24) | (tiff[5] << 16) | (tiff[6] << 8) | tiff[7];
        int entryCount = littleEndian
            ? BitConverter.ToUInt16(tiff, ifdOffset)
            : (tiff[ifdOffset] << 8) | tiff[ifdOffset + 1];
        for (int index = 0; index < entryCount; index++) {
            int entry = ifdOffset + 2 + index * 12;
            int tag = littleEndian
                ? BitConverter.ToUInt16(tiff, entry)
                : (tiff[entry] << 8) | tiff[entry + 1];
            if (tag != 274) continue;
            if (littleEndian) {
                tiff[entry + 8] = (byte)orientation;
                tiff[entry + 9] = (byte)(orientation >> 8);
            } else {
                tiff[entry + 8] = (byte)(orientation >> 8);
                tiff[entry + 9] = (byte)orientation;
            }
            return tiff;
        }
        throw new InvalidOperationException("Encoded TIFF did not contain an orientation entry.");
    }

    private sealed class SlowFallbackCodec : IOfficeRasterImageCodec {
        public bool TryDecode(byte[] encodedBytes, string? contentType, out OfficeRasterImage? image) {
            Thread.Sleep(100);
            image = new OfficeRasterImage(16, 16, OfficeColor.Purple);
            return true;
        }
    }
}
