using System.Text;
using OfficeIMO.Drawing;
using OfficeIMO.Html;
using OfficeIMO.Html.Pdf;
using PdfCore = OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class HtmlRenderingTests {
    [Fact]
    public void HtmlShadows_PositiveSpreadSharpensSmallCircularCorners() {
        HtmlRenderPage page = RenderShadowSpread("2px", 8);
        HtmlRenderShape shadow = Assert.Single(page.Visuals.OfType<HtmlRenderShape>(),
            shape => shape.Source == "div#box:box-shadow");
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(page.CreateDrawing());

        Assert.Equal(6.625D, shadow.Shape.CornerRadius, 6);
        // Independent native print and screen controls fully cover these pixels.
        Assert.Equal(OfficeColor.Red, raster.GetPixel(26, 26));
        Assert.Equal(72D, Assert.Single(page.Visuals.OfType<HtmlRenderShape>(),
            shape => shape.Source == "div#tail").Y, 6);
    }

    [Theory]
    [InlineData("transparent", 255)]
    [InlineData("rgba(0,0,255,0.25)", 191)]
    public void HtmlShadows_OuterShadowStaysOutsideTransparentBorderBox(string background, int centerRed) {
        var options = new HtmlRenderOptions {
            Mode = HtmlRenderMode.Continuous, ViewportWidth = 160D, ViewportHeight = 120D, Margins = HtmlRenderMargins.All(0D)
        };
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(
            "<div style='margin:20px;width:80px;height:60px;box-shadow:0 0 0 6px #000;background:" + background + "'></div>"), options);

        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(rendered.Pages[0].CreateDrawing());

        Assert.InRange(raster.GetPixel(60, 50).R, centerRed - 2, centerRed + 2);
        Assert.Equal(OfficeColor.Black, raster.GetPixel(17, 50));
    }

    [Fact]
    public void HtmlBorders_GradientBorderImagePaintsTheBorderAreaOnly() {
        var options = new HtmlRenderOptions {
            Mode = HtmlRenderMode.Continuous, ViewportWidth = 120D, ViewportHeight = 80D, Margins = HtmlRenderMargins.All(0D)
        };
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(
            "<div style='margin:10px;width:60px;height:30px;border:6px solid transparent;border-image:linear-gradient(red,red) 1'></div>"), options);

        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(rendered.Pages[0].CreateDrawing());

        Assert.Equal(OfficeColor.Red, raster.GetPixel(13, 30));
        Assert.Equal(OfficeColor.White, raster.GetPixel(40, 30));
    }

    [Fact]
    public void HtmlBackgrounds_ClipTextShowsTextInsteadOfAFilledBarAndReportsIt() {
        var options = new HtmlRenderOptions {
            Mode = HtmlRenderMode.Continuous, ViewportWidth = 200D, ViewportHeight = 60D, Margins = HtmlRenderMargins.All(0D)
        };
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(
            "<p style='margin:0;background:linear-gradient(90deg,#ff0000,#0000ff);background-clip:text;color:transparent'>Word</p>"), options);

        OfficeDrawingText text = Assert.Single(DrawingTestTraversal.Elements(rendered.Pages[0].CreateDrawing()).OfType<OfficeDrawingText>());
        Assert.Equal(255, text.Color!.Value.A);
        Assert.InRange(text.Color!.Value.R, 120, 135);
        Assert.DoesNotContain(rendered.Pages[0].Visuals.OfType<HtmlRenderShape>(), shape => shape.Shape.FillGradient != null);
        Assert.Contains(rendered.Diagnostics, item => item.Code == HtmlRenderDiagnosticCodes.BackgroundImageValueUnsupported);
    }

    [Fact]
    public void HtmlShadows_SmallEllipticalSpreadAdjustsEachAxis() {
        HtmlRenderPage page = RenderShadowSpread("2px 12px 0 2px / 12px 2px 12px 2px", 8);
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(page.CreateDrawing());

        // The small horizontal and vertical axes sharpen independently while
        // the larger axes and the authored square corner retain their shape.
        Assert.Equal(OfficeColor.Red, raster.GetPixel(28, 26));
        Assert.Equal(OfficeColor.Red, raster.GetPixel(117, 28));
        Assert.Equal(OfficeColor.Red, raster.GetPixel(119, 79));
        Assert.Equal(OfficeColor.White, raster.GetPixel(24, 24));
    }

    [Theory]
    [InlineData(0, 8, 0)]
    [InlineData(8, 8, 16)]
    [InlineData(12, 8, 20)]
    [InlineData(2, 0, 2)]
    [InlineData(2, -4, 0)]
    [InlineData(8, -4, 4)]
    public void HtmlShadows_SpreadKeepsZeroThresholdAndNegativeRadiusBoundaries(
        int radius, int spread, int expectedRadius) {
        HtmlRenderPage page = RenderShadowSpread(radius + "px", spread);
        HtmlRenderShape shadow = Assert.Single(page.Visuals.OfType<HtmlRenderShape>(),
            shape => shape.Source == "div#box:box-shadow");

        Assert.Equal(expectedRadius, shadow.Shape.CornerRadius, 6);
        Assert.Equal(32D - spread, shadow.X, 6);
        Assert.Equal(32D - spread, shadow.Y, 6);
        Assert.Equal(80D + spread * 2D, shadow.Width, 6);
        Assert.Equal(40D + spread * 2D, shadow.Height, 6);
    }

    [Theory]
    [InlineData("0", 44, 44)]
    [InlineData("0 2px 0 2px / 12px 2px 12px 2px", 44, 44)]
    [InlineData("12px 2px 12px 2px / 0 2px 0 2px", 44, 44)]
    [InlineData("2px", 46, 46)]
    [InlineData("2px 12px 0 2px / 12px 2px 12px 2px", 48, 46)]
    [InlineData("12px 2px 0 2px / 2px 12px 12px 2px", 46, 48)]
    public void HtmlShadows_NegativeInsetSpreadKeepsSquareAndSmallRoundedHoleCorners(
        string radii, int holeX, int holeY) {
        HtmlRenderPage page = RenderShadowSpread(radii, -8, inset: true);
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(page.CreateDrawing());

        // Offsetting the expanded hole exposes the same square/small-radius
        // boundary that independent native print and screen controls show.
        Assert.Equal(OfficeColor.White, raster.GetPixel(holeX, holeY));
        Assert.Equal(OfficeColor.Red, raster.GetPixel(43, 43));
    }

    private static HtmlRenderPage RenderShadowSpread(string radii, int spread, bool inset = false) =>
        Assert.Single(HtmlRenderTestDriver.Render("<!doctype html><style>"
            + "html,body{margin:0;padding:0;font-size:0;line-height:0;background:white}"
            + "body{padding:32px}</style>"
            + "<div id='box' style='width:80px;height:40px;background:white;border-radius:" + radii
            + ";box-shadow:" + (inset ? "20px 20px" : "0 0") + " 0 " + spread
            + "px red" + (inset ? " inset" : "") + "'></div>"
            + "<div id='tail' style='width:80px;height:2px;background:blue'></div>", new HtmlRenderOptions {
                ViewportWidth = 240D, ViewportHeight = 180D,
                Margins = HtmlRenderMargins.All(0D),
                UserAgentStyles = HtmlRenderUserAgentStyleMode.Browser,
                AllowSystemFontFallback = false
            }).Pages);

    [Fact]
    public void HtmlShadows_HalfHeightRadiusRendersRoundedShadowAndClipInPdf() {
        const string html = "<body style='margin:0'><div id='rounded' style='width:98.399px;height:52.4px;border-radius:26.200000000000003px;box-shadow:0 2px 4px black;overflow:hidden;background:white'>Rounded shadow</div></body>";
        var options = new HtmlRenderOptions {
            ViewportWidth = 120D,
            ViewportHeight = 70D,
            Margins = HtmlRenderMargins.All(0D)
        };

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html, options);
        HtmlRenderShape shadow = Assert.Single(rendered.Pages[0].Visuals.OfType<HtmlRenderShape>(),
            shape => shape.Source == "div#rounded:box-shadow");
        Assert.Equal(OfficeShapeKind.RoundedRectangle, shadow.Shape.Kind);
        Assert.Equal(26.2D, shadow.Shape.CornerRadius, 6);
        Assert.True(shadow.Shape.CornerRadius <= shadow.Height / 2D);
        Assert.Contains(EnumerateRenderVisuals(rendered.Pages[0].Visuals).OfType<HtmlRenderPathClipGroup>(),
            group => group.Source == "div#rounded");

        byte[] pdf = (HtmlConversionDocument.Parse(html).ToPdf(new HtmlPdfExportOptions {
            Mode = HtmlRenderMode.Paged,
            PageSize = new OfficePageSize(global::OfficeIMO.OfficeLength.Inches(120D / HtmlRenderOptions.CssPixelsPerInch), global::OfficeIMO.OfficeLength.Inches(70D / HtmlRenderOptions.CssPixelsPerInch)),
            HonorCssPageRules = false,
            Margins = HtmlRenderMargins.All(0D)
        })).ToBytes();
        string pdfText = PdfCore.PdfReadDocument.Open(pdf).ExtractText();
        Assert.Contains("Rounded", pdfText, StringComparison.Ordinal);
        Assert.Contains("shadow", pdfText, StringComparison.Ordinal);
    }

    [Fact]
    public void HtmlShadows_OuterBlurFlowsThroughPngSvgAndSearchablePdf() {
        const string html = "<div id='shadow' style='width:28px;height:16px;margin:4px 0 0 8px;border-radius:4px;background:#ffffff;box-shadow:4px 3px 4px rgba(255,0,0,.5);font-size:6px;line-height:8px'>ShadowPdf</div>";
        var options = new HtmlRenderOptions {
            ViewportWidth = 50D,
            ViewportHeight = 30D,
            Margins = HtmlRenderMargins.All(0D),
            BackgroundColor = OfficeColor.Transparent
        };

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html), options);
        HtmlRenderShape carrier = Assert.Single(rendered.Pages[0].Visuals.OfType<HtmlRenderShape>(), shape => shape.Source == "div#shadow:box-shadow");
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(rendered.Pages[0].CreateDrawing());
        string svg = Encoding.UTF8.GetString(HtmlConversionDocument.Parse(html).ToImage(options.WithFormat(OfficeImageExportFormat.Svg)).Bytes);
        HtmlPdfExportOptions pdfOptions = new HtmlPdfExportOptions();
        pdfOptions = new HtmlPdfExportOptions {
            Mode = HtmlRenderMode.Paged,
            PageSize = new OfficePageSize(global::OfficeIMO.OfficeLength.Inches(50D / HtmlRenderOptions.CssPixelsPerInch), global::OfficeIMO.OfficeLength.Inches(30D / HtmlRenderOptions.CssPixelsPerInch)),
            HonorCssPageRules = false,
            Margins = HtmlRenderMargins.All(0D),
            BackgroundColor = OfficeColor.Transparent
        };
        byte[] pdf = (OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToPdf(pdfOptions)).ToBytes();
        string rawPdf = Encoding.ASCII.GetString(pdf);
        string pdfText = string.Concat(PdfCore.PdfReadDocument.Open(pdf).ExtractText().Where(character => !char.IsWhiteSpace(character)));

        Assert.NotNull(carrier.Shape.Shadow);
        Assert.Equal(4D, carrier.Shape.Shadow!.BlurRadius, 3);
        Assert.Equal(128D / 255D, carrier.Shape.Shadow.Opacity, 3);
        Assert.True(raster.GetPixel(38, 12).R > raster.GetPixel(38, 12).B);
        Assert.True(raster.GetPixel(38, 12).A > 0);
        // The PDF scene paints the blurred shadow once, as an image with a soft mask, and the SVG reuses it.
        Assert.Contains("<image", svg, StringComparison.Ordinal);
        Assert.Contains("/SMask", rawPdf, StringComparison.Ordinal);
        Assert.Contains("/Type /ExtGState", rawPdf, StringComparison.Ordinal);
        Assert.Contains("ShadowPdf", pdfText, StringComparison.Ordinal);
        Assert.DoesNotContain(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.BoxShadowValueUnsupported);
        Assert.DoesNotContain(OfficeIMO.Html.HtmlConversionDocument.Parse(html).ConvertToPdfWithEvidence(pdfOptions).Report.Warnings, warning => warning.Severity == PdfCore.PdfConversionWarningSeverity.Error);
    }

    [Fact]
    public void HtmlShadows_MultipleOuterLayersAndSignedSpreadUseCssPaintOrder() {
        const string html = "<body style='margin:0'><div id='shadow' style='width:20px;height:10px;margin:10px;background:white;box-shadow:0 0 0 3px red,4px 0 0 -1px blue'></div></body>";
        var options = new HtmlRenderOptions {
            ViewportWidth = 45D,
            ViewportHeight = 30D,
            Margins = HtmlRenderMargins.All(0D),
            BackgroundColor = OfficeColor.Transparent
        };

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html), options);
        HtmlRenderShape[] shadows = rendered.Pages[0].Visuals
            .OfType<HtmlRenderShape>()
            .Where(shape => shape.Source?.StartsWith("div#shadow:box-shadow[", StringComparison.Ordinal) == true)
            .ToArray();
        string svg = Encoding.UTF8.GetString(HtmlConversionDocument.Parse(html).ToImage(options.WithFormat(OfficeImageExportFormat.Svg)).Bytes);

        Assert.Equal(2, shadows.Length);
        HtmlRenderShape red = Assert.Single(shadows, shape => shape.Source == "div#shadow:box-shadow[0]");
        HtmlRenderShape blue = Assert.Single(shadows, shape => shape.Source == "div#shadow:box-shadow[1]");
        Assert.Equal(7D, red.X, 3);
        Assert.Equal(26D, red.Width, 3);
        Assert.Equal(11D, blue.X, 3);
        Assert.Equal(18D, blue.Width, 3);
        Assert.True(blue.PaintOrder < red.PaintOrder);
        Assert.Equal(4D, blue.Shape.Shadow!.OffsetX, 3);
        Assert.Contains("fill=\"#FF0000\"", svg, StringComparison.Ordinal);
        Assert.Contains("fill=\"#0000FF\"", svg, StringComparison.Ordinal);
        Assert.DoesNotContain(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.BoxShadowValueUnsupported);
    }

    [Fact]
    public void HtmlShadows_ResolveContainerUnitsAgainstTheActiveQueryContainer() {
        const string html = "<section style='width:200px;height:100px;margin:0;container-type:size'>"
            + "<div id='shadow' style='width:20px;height:20px;margin:0;background:white;box-shadow:10cqw 10cqh 5cqw 2cqh red'></div>"
            + "</section>";

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html, new HtmlRenderOptions {
            ViewportWidth = 1000D,
            ViewportHeight = 500D,
            Margins = HtmlRenderMargins.All(0D)
        });

        HtmlRenderShape shadow = Assert.Single(
            rendered.Pages[0].Visuals.OfType<HtmlRenderShape>(),
            shape => shape.Source == "div#shadow:box-shadow");
        Assert.Equal(20D, shadow.Shape.Shadow!.OffsetX, 3);
        Assert.Equal(10D, shadow.Shape.Shadow.OffsetY, 3);
        Assert.Equal(10D, shadow.Shape.Shadow.BlurRadius, 3);
        Assert.Equal(24D, shadow.Width, 3);
        Assert.DoesNotContain(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.BoxShadowValueUnsupported);
    }

    [Fact]
    public void HtmlShadows_InsetSpreadAndBlurAreClippedAcrossPngAndSvg() {
        const string html = "<body style='margin:0'><div id='inset-shadow' style='width:30px;height:20px;margin:5px;border-radius:4px;background:white;box-shadow:inset 3px 0 2px 2px rgba(255,0,0,.8)'></div></body>";
        var options = new HtmlRenderOptions {
            ViewportWidth = 40D,
            ViewportHeight = 30D,
            Margins = HtmlRenderMargins.All(0D),
            BackgroundColor = OfficeColor.Transparent
        };

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html), options);
        HtmlRenderPathClipGroup group = Assert.Single(
            EnumerateRenderVisuals(rendered.Pages[0].Visuals).OfType<HtmlRenderPathClipGroup>(),
            item => item.Source == "div#inset-shadow:box-shadow[0]:inset");
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(rendered.Pages[0].CreateDrawing());
        string svg = Encoding.UTF8.GetString(HtmlConversionDocument.Parse(html).ToImage(options.WithFormat(OfficeImageExportFormat.Svg)).Bytes);
        HtmlPdfExportOptions pdfOptions = new HtmlPdfExportOptions();
        pdfOptions = new HtmlPdfExportOptions {
            Mode = HtmlRenderMode.Paged,
            PageSize = new OfficePageSize(global::OfficeIMO.OfficeLength.Inches(40D / HtmlRenderOptions.CssPixelsPerInch), global::OfficeIMO.OfficeLength.Inches(30D / HtmlRenderOptions.CssPixelsPerInch)),
            HonorCssPageRules = false,
            Margins = HtmlRenderMargins.All(0D),
            BackgroundColor = OfficeColor.Transparent
        };
        byte[] pdf = (OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToPdf(pdfOptions)).ToBytes();

        Assert.Equal(5, group.Visuals.Count);
        Assert.True(raster.GetPixel(7, 15).R > raster.GetPixel(7, 15).G);
        Assert.True(raster.GetPixel(20, 15).G > 220);
        Assert.Contains("fill-rule=\"evenodd\"", svg, StringComparison.Ordinal);
        Assert.Contains("clip-path=", svg, StringComparison.Ordinal);
        Assert.Equal(1, PdfCore.PdfInspector.Inspect(pdf).PageCount);
        Assert.Contains("/Type /ExtGState", Encoding.ASCII.GetString(pdf), StringComparison.Ordinal);
        Assert.DoesNotContain(OfficeIMO.Html.HtmlConversionDocument.Parse(html).ConvertToPdfWithEvidence(pdfOptions).Report.Warnings, warning => warning.Severity == PdfCore.PdfConversionWarningSeverity.Error);
        Assert.DoesNotContain(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.BoxShadowValueUnsupported);
    }

    [Fact]
    public void HtmlShadows_LayerLimitIsBoundedAndCataloged() {
        const string html = "<div id='limited' style='width:20px;height:20px;background:white;box-shadow:0 1px red,0 2px green,0 3px blue'></div>";
        var options = new HtmlRenderOptions {
            ViewportWidth = 40D,
            ViewportHeight = 40D,
            Margins = HtmlRenderMargins.All(0D),
            MaxBoxShadowLayers = 2
        };

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html), options);
        HtmlDiagnostic diagnostic = Assert.Single(rendered.NativeDiagnostics, item => item.Code == HtmlRenderDiagnosticCodes.BoxShadowLayerLimit);

        Assert.Equal(2, rendered.Pages[0].Visuals.OfType<HtmlRenderShape>().Count(shape => shape.Source?.StartsWith("div#limited:box-shadow[", StringComparison.Ordinal) == true));
        Assert.Contains("layers=3;limit=2", diagnostic.Detail, StringComparison.Ordinal);
        Assert.Equal(2, options.Clone().MaxBoxShadowLayers);
        Assert.Contains(HtmlRenderDiagnosticCodes.BoxShadowLayerLimit, HtmlRenderDiagnosticCodes.All);
        Assert.True(HtmlDiagnosticCatalog.TryGet(HtmlRenderDiagnosticCodes.BoxShadowLayerLimit, out _));

        options.MaxBoxShadowLayers = 0;
        Assert.Throws<ArgumentOutOfRangeException>(() => HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html), options));
    }

    [Fact]
    public void HtmlShadows_UnsupportedFormsUseCatalogedDiagnostics() {
        const string html = "<div id='invalid-shadow' style='width:20px;height:20px;box-shadow:0 1px -2px black'></div>";

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html), new HtmlRenderOptions {
            ViewportWidth = 30D,
            ViewportHeight = 30D,
            Margins = HtmlRenderMargins.All(0D)
        });

        HtmlDiagnostic diagnostic = Assert.Single(rendered.NativeDiagnostics, item => item.Code == HtmlRenderDiagnosticCodes.BoxShadowValueUnsupported);

        Assert.Equal("div#invalid-shadow", diagnostic.Source);
        Assert.DoesNotContain(rendered.Pages[0].Visuals.OfType<HtmlRenderShape>(), shape => shape.Source == "div#invalid-shadow:box-shadow");
        Assert.Contains(HtmlRenderDiagnosticCodes.BoxShadowValueUnsupported, HtmlRenderDiagnosticCodes.All);
        Assert.True(HtmlDiagnosticCatalog.TryGet(HtmlRenderDiagnosticCodes.BoxShadowValueUnsupported, out _));
        Assert.True(HtmlComputedStyleEngine.IsApplicableSupports("(box-shadow:0 1px 2px rgba(0,0,0,.2))"));
        Assert.True(HtmlComputedStyleEngine.IsApplicableSupports("(box-shadow:0 1px 2px 0 black)"));
        Assert.True(HtmlComputedStyleEngine.IsApplicableSupports("(box-shadow:inset 0 1px 2px black)"));
        Assert.True(HtmlComputedStyleEngine.IsApplicableSupports("(box-shadow:0 1px 2px 3px black)"));
        Assert.True(HtmlComputedStyleEngine.IsApplicableSupports("(box-shadow:0 1px black, 0 2px blue)"));
        Assert.False(HtmlComputedStyleEngine.IsApplicableSupports("(box-shadow:0 1px -2px black)"));
    }

    [Fact]
    public void HtmlTextShadows_RenderInheritedLayersAsArtifactsAcrossSvgAndPdf() {
        const string html = "<p id='shadow' style='margin:4px;font:12px/16px Arial;text-shadow:2px 1px 0 rgba(255,0,0,.5),-1px 0 3px blue'><span>ShadowText</span></p>";
        var options = new HtmlRenderOptions {
            ViewportWidth = 100D,
            ViewportHeight = 28D,
            Margins = HtmlRenderMargins.All(0D),
            BackgroundColor = OfficeColor.White
        };

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html, options);
        HtmlRenderSemanticGroup[] artifacts = EnumerateRenderVisuals(rendered.Pages[0].Scene)
            .OfType<HtmlRenderSemanticGroup>()
            .Where(group => group.Role == HtmlRenderSemanticGroupRole.Artifact
                && group.Source?.Contains(":text-shadow", StringComparison.Ordinal) == true)
            .ToArray();
        HtmlRenderSemanticGroup red = Assert.Single(artifacts, group => group.Source == "span:text-shadow[0]");
        HtmlRenderSemanticGroup blue = Assert.Single(artifacts, group => group.Source == "span:text-shadow[1]");
        string svg = Encoding.UTF8.GetString(HtmlConversionDocument.Parse(html).ToImage(options.WithFormat(OfficeImageExportFormat.Svg)).Bytes);
        var pdfOptions = new HtmlPdfExportOptions {
            Mode = HtmlRenderMode.Paged,
            PageSize = new OfficePageSize(global::OfficeIMO.OfficeLength.Inches(100D / HtmlRenderOptions.CssPixelsPerInch), global::OfficeIMO.OfficeLength.Inches(28D / HtmlRenderOptions.CssPixelsPerInch)),
            HonorCssPageRules = false,
            Margins = HtmlRenderMargins.All(0D),
            BackgroundColor = OfficeColor.White
        };
        byte[] pdf = (HtmlConversionDocument.Parse(html).ToPdf(pdfOptions)).ToBytes();
        string extracted = string.Concat(PdfCore.PdfDocument.Load(new System.IO.MemoryStream(pdf)).ExtractText().Where(character => !char.IsWhiteSpace(character)));

        Assert.Equal(2, artifacts.Length);
        HtmlRenderEffectGroup redSample = Assert.IsType<HtmlRenderEffectGroup>(Assert.Single(red.Visuals));
        Assert.Equal(9, blue.Visuals.Count);
        Assert.Equal(128D / 255D, redSample.Opacity, 3);
        Assert.All(blue.Visuals, visual => Assert.IsType<HtmlRenderEffectGroup>(visual));
        Assert.Contains("fill=\"#FF0000\"", svg, StringComparison.Ordinal);
        Assert.Contains("fill=\"#0000FF\"", svg, StringComparison.Ordinal);
        Assert.Equal("ShadowText", extracted);
        Assert.DoesNotContain(rendered.Diagnostics, diagnostic =>
            diagnostic.Code == HtmlRenderDiagnosticCodes.TextShadowValueUnsupported
            || diagnostic.Code == HtmlRenderDiagnosticCodes.TextShadowLayerLimit);
        Assert.True(HtmlComputedStyleEngine.IsApplicableSupports("(text-shadow:1px 2px 3px rgba(0,0,0,.4))"));
    }

    [Fact]
    public void HtmlTextShadows_AreBoundedAndDiagnoseInvalidSyntax() {
        const string limitedHtml = "<p id='limited' style='text-shadow:0 1px red,0 2px green,0 3px blue'>Limited</p>";
        var options = new HtmlRenderOptions {
            ViewportWidth = 100D,
            ViewportHeight = 40D,
            Margins = HtmlRenderMargins.All(0D),
            MaxTextShadowLayers = 2
        };

        HtmlRenderDocument limited = HtmlRenderTestDriver.Render(limitedHtml, options);
        HtmlDiagnostic limit = Assert.Single(limited.NativeDiagnostics, diagnostic =>
            diagnostic.Code == HtmlRenderDiagnosticCodes.TextShadowLayerLimit);
        HtmlRenderDocument invalid = HtmlRenderTestDriver.Render(
            "<p id='invalid' style='text-shadow:1px 2px -3px red'>Invalid</p>",
            options);

        Assert.Equal(2, EnumerateRenderVisuals(limited.Pages[0].Scene)
            .OfType<HtmlRenderSemanticGroup>()
            .Count(group => group.Role == HtmlRenderSemanticGroupRole.Artifact
                && group.Source?.Contains(":text-shadow", StringComparison.Ordinal) == true));
        Assert.Contains("layers=3;limit=2", limit.Detail, StringComparison.Ordinal);
        Assert.Single(invalid.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.TextShadowValueUnsupported);
        Assert.Equal(2, options.Clone().MaxTextShadowLayers);
        Assert.Contains(HtmlRenderDiagnosticCodes.TextShadowLayerLimit, HtmlRenderDiagnosticCodes.All);
        Assert.Contains(HtmlRenderDiagnosticCodes.TextShadowValueUnsupported, HtmlRenderDiagnosticCodes.All);
        Assert.True(HtmlDiagnosticCatalog.TryGet(HtmlRenderDiagnosticCodes.TextShadowLayerLimit, out _));
        Assert.True(HtmlDiagnosticCatalog.TryGet(HtmlRenderDiagnosticCodes.TextShadowValueUnsupported, out _));
        Assert.False(HtmlComputedStyleEngine.IsApplicableSupports("(text-shadow:1px 2px -3px red)"));

        options.MaxTextShadowLayers = 0;
        Assert.Throws<ArgumentOutOfRangeException>(() => HtmlRenderTestDriver.Render(limitedHtml, options));
    }

    [Fact]
    public void HtmlTextShadows_DoNotDuplicateVerticalLogicalTextInPdf() {
        const string html = "<p style='margin:0;width:30px;height:90px;font:12px/14px Arial;writing-mode:vertical-rl;text-shadow:1px 1px 2px navy'>VerticalOne</p>";
        var options = new HtmlPdfExportOptions {
            Mode = HtmlRenderMode.Paged,
            PageSize = new OfficePageSize(global::OfficeIMO.OfficeLength.Inches(1D), global::OfficeIMO.OfficeLength.Inches(1.5D)),
            HonorCssPageRules = false,
            Margins = HtmlRenderMargins.All(0D)
        };

        byte[] pdf = (HtmlConversionDocument.Parse(html).ToPdf(options)).ToBytes();
        string extracted = string.Concat(PdfCore.PdfDocument.Load(new System.IO.MemoryStream(pdf)).ExtractText().Where(character => !char.IsWhiteSpace(character)));

        Assert.Equal("VerticalOne", extracted);
    }
}
