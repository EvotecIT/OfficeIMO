using OfficeIMO.Drawing;
using OfficeIMO.Html;
using OfficeIMO.Html.Pdf;
using OfficeIMO.Tests;
using PdfCore = OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Html.Tests;

/// <summary>CSS effects paint the same pixels in PDF and raster output, keep text searchable, and are reported when they are not drawn.</summary>
public sealed class HtmlPaintEffectTests {
    private const string Box = "<div style='width:80px;height:80px;background:red;";
    private const string InnerBox = "<div style='position:absolute;left:20px;top:20px;width:40px;height:40px;background:red;";

    [Theory]
    // Masks.
    [InlineData(Box + "mask-image:linear-gradient(to right,#000 50%,transparent 50%)'></div>", 20, 40, "#f00", 60, 40, "#fff")]
    [InlineData("<svg style='display:block' width='80' height='80'><mask id='m'><rect width='40' height='80' fill='white'/></mask><rect width='80' height='80' fill='red' mask='url(#m)'/></svg>",
        20, 40, "#f00", 60, 40, "#fff")]
    [InlineData("<svg style='display:block' width='80' height='80'><mask id='m' maskContentUnits='objectBoundingBox'><rect width='.5' height='1' fill='white'/></mask><rect x='20' width='40' height='80' fill='red' mask='url(#m)'/></svg>",
        30, 40, "#f00", 50, 40, "#fff")]
    [InlineData("<table style='border-spacing:0'><tr style='mask-image:linear-gradient(to right,#000 50%,transparent 50%)'><td style='width:38px;height:40px;background:red'><td style='width:38px;background:red'></table>",
        20, 20, "#f00", 60, 20, "#fff")]
    // Percentages refer to the viewport, also in object units.
    [InlineData("<svg style='display:block' width='80' height='80'><mask id='m' maskContentUnits='objectBoundingBox'><g><rect width='.625%' height='1.25%' fill='white'/></g></mask><rect width='80' height='80' fill='red' mask='url(#m)'/></svg>",
        20, 40, "#f00", 60, 40, "#fff")]
    [InlineData("<svg style='display:block' width='80' height='80'><mask id='m' maskContentUnits='objectBoundingBox'><rect id='t' width='50%' height='100%' fill='white'/></mask><rect width='80' height='40' fill='red' mask='url(#m)'/><rect y='40' width='80' height='40' fill='blue' mask='url(#n)'/><mask id='n' maskUnits='userSpaceOnUse' x='0' y='0' width='80' height='80'><use href='#t'/></mask></svg>",
        20, 60, "#00f", 60, 60, "#fff")]
    // A masked tile that itself holds a pattern.
    [InlineData("<svg style='display:block' width='80' height='80'><pattern id='p' width='10' height='10' patternUnits='userSpaceOnUse'><rect width='10' height='10' fill='red'/></pattern><mask id='m' maskContentUnits='objectBoundingBox'><rect width='.5' height='1' fill='white'/></mask><pattern id='q' width='40' height='40' patternUnits='userSpaceOnUse'><rect width='40' height='40' fill='url(#p)' mask='url(#m)'/></pattern><rect width='80' height='80' fill='url(#q)'/></svg>",
        54, 24, "#f00", 74, 24, "#fff")]
    // A body without margins still masks its content.
    [InlineData("<style>body{mask-image:linear-gradient(to right,#000 50%,transparent 50%)}</style>" + Box + "'></div>", 20, 40, "#f00", 60, 40, "#fff")]
    // A mask moves with content that is placed after its layout.
    [InlineData("<div style='height:40px'></div><table style='border-spacing:0'><td style='padding:0'><div style='width:80px;height:40px;background:red;mask-image:linear-gradient(#000 50%,transparent 50%)'></div></table>",
        40, 50, "#f00", 40, 70, "#fff")]
    // An address with slashes, and coloured luminance, which PDF weighs differently.
    [InlineData(Box + "mask:url(data:image/svg+xml;base64,PHN2ZyB4bWxucz0naHR0cDovL3d3dy53My5vcmcvMjAwMC9zdmcnIHdpZHRoPSc4MCcgaGVpZ2h0PSc4MCc+PHJlY3Qgd2lkdGg9JzQwJyBoZWlnaHQ9JzgwJy8+PC9zdmc+) 0 0/80px 80px no-repeat'></div>", 20, 40, "#f00", 60, 40, "#fff")]
    [InlineData(Box + "mask-image:linear-gradient(#0f0,#0f0);mask-mode:luminance'></div>", 20, 40, "#ff4949", 60, 40, "#ff4949")]
    // Blending with the page, inside an isolated group, and between background layers.
    [InlineData("<div style='background:#ff0;height:80px'><div style='background:#0ff;height:40px;mix-blend-mode:multiply'></div></div>", 40, 20, "#0f0", 40, 60, "#ff0")]
    [InlineData("<div style='background:#ff0;height:80px'><div style='position:relative;z-index:1'><div style='background:#0ff;height:40px;mix-blend-mode:multiply'></div></div></div>",
        40, 20, "#0ff", 40, 60, "#ff0")]
    [InlineData("<div style='height:80px;background:linear-gradient(#ff0,#ff0) 0 0/40px 100% no-repeat,#0ff;background-blend-mode:multiply'></div>", 20, 40, "#0f0", 60, 40, "#0ff")]
    [InlineData("<div style='height:80px;background-image:none,linear-gradient(#ff0,#ff0);background-color:#0ff;background-blend-mode:normal,multiply'></div>", 20, 40, "#0f0", 60, 40, "#0f0")]
    [InlineData("<div style='background:#ff0;height:80px'><div style='background:#0ff;height:80px;mix-blend-mode:multiply;transform:perspective(400px) rotateY(20deg)'></div></div>",
        30, 40, "#0f0", 45, 40, "#0f0")]
    // Filters.
    [InlineData(Box + "filter:grayscale(1)'></div>", 20, 40, "#363636", 60, 40, "#363636")]
    [InlineData("<div style='width:30px;height:80px;background:red;filter:drop-shadow(40px 0 0 blue)'></div>", 15, 40, "#f00", 55, 40, "#00f")]
    [InlineData(InnerBox + "filter:blur(4px)'></div>", 40, 40, "#f00", 3, 40, "#fff")]
    // Colour and math functions.
    [InlineData(Box + "background:light-dark(lime,red)'></div>", 20, 40, "#0f0", 60, 40, "#0f0")]
    [InlineData(Box + "--scheme:dark;color-scheme:var(--scheme);background:light-dark(red,lime)'></div>", 20, 40, "#0f0", 60, 40, "#0f0")]
    [InlineData(Box + "background:color-mix(in oklch,white,black)'></div>", 20, 40, "#636363", 60, 40, "#636363")]
    [InlineData(Box + "width:calc(1px*sqrt(1600))'></div>", 35, 40, "#f00", 45, 40, "#fff")]
    [InlineData(Box + "width:round(43px,20px)'></div>", 35, 40, "#f00", 45, 40, "#fff")]
    // A round corner would cover the first point; a beveled one does not.
    [InlineData(Box + "border-radius:40px;corner-shape:bevel'></div>", 15, 15, "#fff", 25, 25, "#f00")]
    // A turned plane is narrower, and in perspective its near edge is taller than its far edge.
    [InlineData(InnerBox + "transform:rotateY(60deg)'></div>", 25, 40, "#fff", 40, 40, "#f00")]
    [InlineData(InnerBox + "transform:perspective(60px) rotateY(45deg)'></div>", 24, 17, "#f00", 53, 17, "#fff")]
    // The front of a turned card is hidden although it has no transform of its own.
    [InlineData("<div style='height:80px;transform-style:preserve-3d;transform:rotateY(180deg)'><div style='height:80px;background:red;backface-visibility:hidden'></div></div>",
        20, 40, "#fff", 60, 40, "#fff")]
    // Shadow styles reach the shadow tree only, and cannot depend on the page around the host.
    [InlineData("<div style='height:40px;background:lime'></div><div><template shadowrootmode='open'><style>:not(:host){visibility:hidden}b,body b{height:40px}b{visibility:visible!important;display:block;background:blue}body b{display:none}</style><b></b></template></div>",
        40, 20, "#0f0", 40, 60, "#00f")]
    // An address that looks like a host selector is left alone.
    [InlineData("<div><template shadowrootmode='open'><style>:host{background:lime;height:80px}.item{height:40px;background:blue url(/assets/:host/icon.png)}</style><div class='item'></div></template></div>",
        40, 20, "#00f", 40, 60, "#0f0")]
    // Layers of a shadow tree do not order those of the page, and a slot named before ::slotted() counts.
    [InlineData("<style>@layer a,b;@layer a{p{background:red}}@layer b{p{background:lime}}p{margin:0;height:40px}</style><p></p><div><template shadowrootmode='open'><style>@layer b{i{color:red}}::slotted(b){display:block;height:40px;background:red}slot[name=x]::slotted(b){background:blue}</style><slot name='x'></slot></template><b slot='x'></b></div>",
        40, 20, "#0f0", 40, 60, "#00f")]
    [InlineData("<div style='background:red!important'><template shadowrootmode='open'><style>:is(:host){background:lime!important;height:80px}:host>i+i{color:red}body i+i{height:80px;background:red}i{display:block}</style><i></i><i></i></template></div>",
        20, 40, "#0f0", 60, 40, "#0f0")]
    // Escapes and comments are not shadow selectors, and a slot name that cannot be read styles no slot.
    [InlineData("<div class='on'><template shadowrootmode='open'><style>:host(/*)*/.on){background:lime}.\\:host{height:40px;background:blue}::slotted(b){display:block;height:40px}/**/slot[ name = 'x' ]::slotted(b){background:lime}slot[name='\\78']::slotted(b){background:red}</style><i class=':host' style='display:block'></i><slot name='x'></slot></template><b slot='x'></b></div>",
        40, 20, "#00f", 40, 60, "#0f0")]
    [InlineData("<div class='on'><template shadowrootmode='open'><style>:host(.on){background:lime}:host{background:red;height:80px}</style></template></div>",
        20, 40, "#0f0", 60, 40, "#0f0")]
    [InlineData("<div><template shadowrootmode='open'><style>div{height:40px;background:lime}</style><div></div><slot></slot></template><div style='height:40px'></div></div>",
        40, 20, "#0f0", 40, 60, "#fff")]
    public void EffectPaintsTheSamePixelsInPdfAndRaster(string html, int x1, int y1, string color1, int x2, int y2, string color2) {
        string page = "<!doctype html><style>@page{size:80px 80px;margin:0}body{margin:0}</style>" + html;

        PdfCore.PdfDocumentConversionResult result = HtmlConversionDocument.Parse(page).ConvertToPdfWithEvidence(new HtmlPdfExportOptions());
        OfficeRasterImage pdf = OfficeDrawingRasterRenderer.Render(PdfCore.PdfPageImageRenderer.RenderPage(result.ToBytes()), background: OfficeColor.White);
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(HtmlRenderTestDriver.Render(page, new HtmlRenderOptions {
            Mode = HtmlRenderMode.Paged
        }).Pages[0].CreateDrawing(), background: OfficeColor.White);

        foreach ((string output, OfficeRasterImage image) in new[] { ("PDF", pdf), ("raster", raster) }) {
            AssertPixel(output, image, x1, y1, color1);
            AssertPixel(output, image, x2, y2, color2);
        }
    }

    [Theory]
    [InlineData("perspective(300px) rotateY(30deg)", 0)]
    [InlineData("perspective(60px) rotateY(80deg)", 1)]
    public void WidePage_DrawsAndReportsEffectsOfTheFittedLayoutOnly(string transform, int warnings) {
        // The page is laid out again on a wider surface, because the second box does not fit.
        const string page = "<style>@page{size:400px 200px;margin:0}body{margin:0}</style><div style='width:200px;height:50px;background:red;transform:";
        HtmlRenderDocument Render(string rest) => HtmlRenderEngine.Render(HtmlConversionDocument.Parse(page + transform + "'></div>" + rest),
            new HtmlRenderOptions { Mode = HtmlRenderMode.Paged, HonorCssPageRules = true, AutoFitWidePrintRoot = true });
        HtmlRenderDocument fitted = Render("<div style='width:800px;height:10px;background:blue'></div>");

        Assert.Equal(800D, fitted.Pages[0].Width, 1);
        Assert.Equal(warnings, fitted.NativeDiagnostics.Count(item => item.Code == HtmlRenderDiagnosticCodes.TransformValueUnsupported));
        Assert.Equal(1 - warnings, Images(fitted).Length);
        Assert.Equal(Images(Render("")), Images(fitted));

        static string[] Images(HtmlRenderDocument document) => document.Pages[0].Visuals.OfType<HtmlRenderImage>()
            .Select(image => image.Width + "x" + image.Height + ":" + Convert.ToBase64String(image.Bytes)).ToArray();
    }

    [Theory]
    [InlineData(null, 800D, 0)]
    [InlineData(600, 400D, 1)]
    public void WidePage_FitsTheContentOfAnEffectThatCouldNotBeDrawn(int? maximumSurface, double pageWidth, int overflowWarnings) {
        // The turned box fits the sheet, but its bitmap exceeds the output limit and the box is drawn unturned.
        var options = new HtmlRenderOptions { Mode = HtmlRenderMode.Paged, HonorCssPageRules = true, AutoFitWidePrintRoot = true, MaxOutputBytes = 64 };
        if (maximumSurface is int maximum) options.MaxSurfaceWidth = maximum;
        HtmlRenderDocument rendered = HtmlRenderEngine.Render(HtmlConversionDocument.Parse(
            "<style>@page{size:400px 200px;margin:0}body{margin:0}</style><div style='width:800px;height:50px;background:red;transform-origin:0 0;transform:perspective(3000px) rotateY(60deg)'></div>"), options);

        Assert.Equal(pageWidth, rendered.Pages[0].Width, 1);
        Assert.Equal(overflowWarnings, rendered.NativeDiagnostics.Count(item => item.Code == HtmlRenderDiagnosticCodes.PrintFitOverflowUnresolved));
        Assert.Single(rendered.NativeDiagnostics, item => item.Code == HtmlRenderDiagnosticCodes.TransformValueUnsupported);
    }

    [Fact]
    public void WidePage_MasksOfADiscardedLayoutDoNotUseUpTheAllowance() {
        // The masks are read again for every layout. Together they fit the allowance once, but not twice.
        string mask = Convert.ToBase64String(OfficeRasterImageEncoder.Encode(new OfficeRasterImage(4000, 3000, OfficeColor.White), OfficeImageExportFormat.Png));
        string box = "<div style='width:50px;height:20px;background:red;mask:url(data:image/png;base64," + mask + ") 0 0/50px 20px no-repeat;mask-mode:luminance'></div>";
        HtmlRenderDocument rendered = HtmlRenderEngine.Render(HtmlConversionDocument.Parse(
            "<style>@page{size:400px 200px;margin:0}body{margin:0}</style><div style='width:600px;height:50px;background:blue'></div>" + box + box + box),
            new HtmlRenderOptions { Mode = HtmlRenderMode.Paged, HonorCssPageRules = true, AutoFitWidePrintRoot = true });

        Assert.Equal(600D, rendered.Pages[0].Width, 1);
        Assert.DoesNotContain(rendered.NativeDiagnostics, item => item.Code == HtmlRenderDiagnosticCodes.CssPropertyUnsupported);
    }

    [Fact]
    public void WidePage_IsNotFittedForRoundingInABlur() {
        // The blurred box covers 170px, which at a scale of 6/17 is 60.00000000000001 pixels, which is drawn as 60.
        HtmlRenderDocument Render(bool fit) => HtmlRenderEngine.Render(HtmlConversionDocument.Parse(
            "<style>@page{size:118px 200px;margin:0}body{margin:0}</style><div style='width:66px;height:66px;background:red;filter:blur(17px)'></div>"),
            new HtmlRenderOptions { Mode = HtmlRenderMode.Paged, HonorCssPageRules = true, AutoFitWidePrintRoot = fit });

        Assert.Equal(Render(false).Pages[0].Width, Render(true).Pages[0].Width);
    }

    [Theory]
    [InlineData("-webkit-text-stroke:2px red;color:transparent")]
    [InlineData("color:transparent;text-emphasis:filled circle red")]
    [InlineData("color:transparent;text-emphasis:\"X\" red")]
    [InlineData("color:red;mask-image:linear-gradient(#000,#000)")]
    [InlineData("color:red;filter:blur(1px)")]
    [InlineData("color:red;transform:perspective(300px) rotateY(30deg)")]
    public void PaintedTextStaysSearchable(string style) {
        string page = "<!doctype html><style>@page{size:200px 120px;margin:0}body{margin:0}p{margin:30px 20px;font:bold 40px/1.5 sans-serif}</style><p style='" + style + "'>Word</p>";

        byte[] bytes = HtmlConversionDocument.Parse(page).ConvertToPdfWithEvidence(new HtmlPdfExportOptions()).ToBytes();
        OfficeRasterImage image = OfficeDrawingRasterRenderer.Render(PdfCore.PdfPageImageRenderer.RenderPage(bytes), background: OfficeColor.White);

        Assert.Equal("Word", PdfCore.PdfDocument.Load(new MemoryStream(bytes)).ExtractText().Trim());
        int red = 0;
        for (int y = 0; y < image.Height; y++)
            for (int x = 0; x < image.Width; x++)
                if (image.GetPixel(x, y) is { R: > 200, G: < 120, B: < 120 }) red++;
        Assert.True(red > 50, "Only " + red + " red pixels.");
    }

    [Theory]
    [InlineData("filter:blur(1px)")]
    [InlineData("transform:perspective(300px) rotateY(30deg)")]
    public void LinksAndBookmarksStillReachRasterizedContent(string style) {
        string page = "<a href='#target'>Go</a><div style='" + style + "'><h1 id='target'>Target</h1></div>";

        PdfCore.PdfDocumentInfo info = PdfCore.PdfInspector.Inspect(HtmlConversionDocument.Parse(page).ToPdf().ToBytes());

        Assert.Contains("html-fragment:target", info.LinkDestinationNames);
        Assert.Equal("Target", Assert.Single(info.Bookmarks).Title);
    }

    [Theory]
    [InlineData("width:anchor-size(width)", "width")]
    [InlineData("made-up-property:1px", "made-up-property")]
    public void DeclarationsThatAreNotDrawnAreReported(string declaration, string property) {
        IReadOnlyList<OfficeDiagnostic> Report(string css) => HtmlRenderTestDriver.Render("<style>p{" + css + "}</style><p>Text</p>").Diagnostics
            .Where(item => item.Code == HtmlRenderDiagnosticCodes.CssPropertyUnsupported).ToList();

        Assert.Contains(property, Assert.Single(Report(declaration)).Message, StringComparison.Ordinal);
        Assert.Single(Report("width:9px;" + declaration));
        // Motion and interaction leave no trace on a page.
        Assert.Empty(Report("transition:color 1s;cursor:pointer;animation:none"));
    }

    [Theory]
    [InlineData("width:anchor-size(width);width:9px")]
    [InlineData("width:9px!important;width:anchor-size(width)")]
    [InlineData("width:anchor-size(width)}p{width:9px")]
    public void OverriddenDeclarationsAreNotReported(string css) =>
        Assert.DoesNotContain(HtmlRenderTestDriver.Render("<style>p{" + css + "}</style><p>Text</p>").Diagnostics,
            item => item.Code == HtmlRenderDiagnosticCodes.CssPropertyUnsupported);

    [Fact]
    public void ThinPlanesStayWithinTheBitmapLimit() {
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(
            "<div style='width:500px;height:20px;overflow:hidden'><div style='width:900000px;height:1px;background:red;transform:perspective(100000000px) rotateY(1deg)'></div></div>",
            new HtmlRenderOptions { Mode = HtmlRenderMode.Continuous, ViewportWidth = 1000D, MaxRasterPixels = 1_000_000 });

        Assert.Single(rendered.Pages);
    }

    [Fact]
    public void OversizedRasterEffectsAreReportedInsteadOfDrawn() {
        const string Shadow = "<div style='width:1000px;height:900px;background:red;filter:drop-shadow(4px 4px blue)'></div>";
        bool IsReported(int boxes) => HtmlRenderTestDriver.Render(string.Concat(Enumerable.Repeat(Shadow, boxes)), new HtmlRenderOptions { Mode = HtmlRenderMode.Continuous, ViewportWidth = 1000D })
            .Diagnostics.Any(item => item.Code == HtmlRenderDiagnosticCodes.CssPropertyUnsupported && item.Message.Contains("drop-shadow", StringComparison.Ordinal));

        // One box fits the bitmap budget of a document. Together the boxes need about twice as much.
        Assert.False(IsReported(1));
        Assert.True(IsReported(36));
    }

    [Theory]
    [InlineData("filter:blur(2px)")]
    [InlineData("filter:drop-shadow(4px 4px 2px blue)")]
    [InlineData("transform:perspective(100px) rotateY(30deg)")]
    public void OutputLimitAndNotTheResourceLimitAppliesToEffectBitmaps(string style) {
        IReadOnlyList<OfficeDiagnostic> Render(HtmlRenderOptions options) => HtmlRenderTestDriver.Render(Box + style + "'></div>", options).Diagnostics;

        Assert.Empty(Render(new HtmlRenderOptions { MaxResourceBytes = 64L }));
        Assert.Single(Render(new HtmlRenderOptions { MaxOutputBytes = 64L }));
    }

    private static void AssertPixel(string output, OfficeRasterImage image, int x, int y, string expected) {
        double scale = image.Width / 80D;
        OfficeColor actual = image.GetPixel((int)((x + 0.5D) * scale), (int)((y + 0.5D) * scale));
        OfficeColor color = OfficeColor.Parse(expected);
        Assert.True(Math.Abs(color.R - actual.R) <= 6 && Math.Abs(color.G - actual.G) <= 6 && Math.Abs(color.B - actual.B) <= 6,
            output + " at " + x + "," + y + ": expected " + expected + " but found " + actual);
    }

    [Fact]
    public void HtmlRender_ReportsAnUnsupportedPropertyOfACellThatLooksLikeTheOthers() {
        const string html = "<style>td{padding:2px}</style><table><tr><td>One</td><td>Two</td></tr><tr><td>Three</td><td style='unknown-property:3px'>Four</td></tr></table>";

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html);

        Assert.Single(rendered.NativeDiagnostics, item => item.Code == HtmlRenderDiagnosticCodes.CssPropertyUnsupported
            && item.Detail == "unknown-property=3px");
    }

    // Equal boxes share their border strokes, but a corner shape strokes them along another line.
    [Fact]
    public void BordersOfSquareCornerShapesDoNotDependOnTheBoxesBefore() {
        const string plain = "<div style='width:60px;height:40px;border:8px solid red;border-right-color:blue'></div>";
        const string shaped = "<div id='shaped' style='width:60px;height:40px;border:8px solid red;border-right-color:blue;border-radius:10px;corner-shape:square'></div>";

        static double[] StrokeWidths(string html) => HtmlRenderEngine.Render(html).Pages[0].Visuals.OfType<HtmlRenderShape>()
            .Where(shape => shape.Source?.Contains("#shaped") == true).Select(shape => shape.Shape.StrokeWidth).ToArray();

        double[] alone = StrokeWidths(shaped);
        Assert.NotEmpty(alone);
        Assert.Equal(alone, StrokeWidths(plain + shaped));
    }
}
