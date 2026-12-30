using System.Text;
using System.Xml.Linq;
using OfficeIMO.Drawing;
using OfficeIMO.Visio;
using Xunit;

namespace OfficeIMO.Tests;

public class VisioImageExport {
    [Fact]
    public void RetainedPngApisHonorEncodedByteLimitForDocumentsAndPages() {
        using var package = new MemoryStream();
        VisioDocument document = VisioDocument.Create(package);
        VisioPage page = document.AddPage("RetainedBounded").Size(OfficeLength.Inches(2), OfficeLength.Inches(1));
        page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1.2, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, page.DefaultUnit)), "Bounded retained PNG export");
        var options = new VisioImageExportOptions {
            MaxOutputBytes = 8L,
            Supersampling = 1
        };

        OfficeLimitExceededException pageToPng = Assert.Throws<OfficeLimitExceededException>(() =>
            page.ToImage(options).Bytes);
        OfficeLimitExceededException documentToPng = Assert.Throws<OfficeLimitExceededException>(() =>
            document.ToImage(options).Bytes);
        using var output = new MemoryStream();
        OfficeLimitExceededException saveAsPng = Assert.Throws<OfficeLimitExceededException>(() =>
            document.SaveAsImage(output, options));

        Assert.Equal(nameof(OfficeImageExportOptions.MaxOutputBytes), pageToPng.LimitName);
        Assert.Equal(nameof(OfficeImageExportOptions.MaxOutputBytes), documentToPng.LimitName);
        Assert.Equal(nameof(OfficeImageExportOptions.MaxOutputBytes), saveAsPng.LimitName);
        Assert.Equal(0L, output.Length);
    }

    [Fact]
    public void VisioPage_PublicRasterExportHonorsEncodedByteLimitAndCancellation() {
        using var package = new MemoryStream();
        VisioDocument document = VisioDocument.Create(package);
        VisioPage page = document.AddPage("Bounded").Size(OfficeLength.Inches(2), OfficeLength.Inches(1));
        page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1.2, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, page.DefaultUnit)), "Bounded Visio raster export");
        var options = new VisioImageExportOptions {
            MaxOutputBytes = 8L,
            Supersampling = 1
        };

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
            page.ToImage(options.WithFormat(OfficeImageExportFormat.Png)));

        Assert.Equal(nameof(OfficeImageExportOptions.MaxOutputBytes), exception.LimitName);
        var imageOptions1 = new VisioImageExportOptions();
        imageOptions1.Format = OfficeImageExportFormat.Png;
        Assert.Throws<OperationCanceledException>(() =>
            page.ToImage(imageOptions1.WithFormat(OfficeImageExportFormat.Png), cancellationToken: new System.Threading.CancellationToken(canceled: true)));
    }

    [Fact]
    public void DirectSvgExportHonorsEncodedByteLimitForPagesAndDocuments() {
        using var package = new MemoryStream();
        VisioDocument document = VisioDocument.Create(package);
        VisioPage page = document.AddPage("BoundedSvg").Size(OfficeLength.Inches(2), OfficeLength.Inches(1));
        page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1.2, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, page.DefaultUnit)), "Bounded Visio SVG export");
        var options = new VisioImageExportOptions { MaxOutputBytes = 8L };

        OfficeLimitExceededException pageException = Assert.Throws<OfficeLimitExceededException>(() =>
            page.ToImage(options.WithFormat(OfficeImageExportFormat.Svg)));
        OfficeLimitExceededException documentException = Assert.Throws<OfficeLimitExceededException>(() =>
            document.ToImage(options.WithFormat(OfficeImageExportFormat.Svg)));

        Assert.Equal(nameof(OfficeImageExportOptions.MaxOutputBytes), pageException.LimitName);
        Assert.Equal(nameof(OfficeImageExportOptions.MaxOutputBytes), documentException.LimitName);
    }

    [Theory]
    [InlineData("clip-path='url(#left)'", "")]
    [InlineData("style='clip-path:url(#left)'", "")]
    [InlineData("class='clipped'", ".clipped{clip-path:url(#left)}")]
    public void EmbeddedSvgPreviewAppliesRootClipPaths(string rootAttributes, string styleSheet) {
        string svg = "<svg xmlns='http://www.w3.org/2000/svg' width='10' height='10' " + rootAttributes + ">" +
                     "<style>" + styleSheet + "</style><defs><clipPath id='left'><rect width='5' height='10'/></clipPath></defs>" +
                     "<rect width='10' height='10' fill='red'/></svg>";
        var diagnostics = new List<OfficeDiagnostic>();

        Assert.True(VisioSvgPreviewRasterizer.TryRasterize(
            Encoding.UTF8.GetBytes(svg), null, null, null, null, null,
            diagnostics, "root-clip.svg", default, out OfficeRasterImage? image));
        OfficeRasterImage raster = Assert.IsType<OfficeRasterImage>(image);
        Assert.Equal(OfficeColor.Red, raster.GetPixel(2, 5));
        Assert.Equal(OfficeColor.Transparent, raster.GetPixel(8, 5));
        Assert.Empty(diagnostics);
    }

    [Fact]
    public void EmbeddedSvgPreviewScalesRootObjectBoundingBoxClipPaths() {
        const string svg = "<svg xmlns='http://www.w3.org/2000/svg' width='100' height='100' clip-path='url(#left)'>" +
                           "<defs><clipPath id='left' clipPathUnits='objectBoundingBox'><rect width='.5' height='1'/></clipPath></defs>" +
                           "<rect width='100' height='100' fill='red'/></svg>";
        var diagnostics = new List<OfficeDiagnostic>();
        Assert.True(VisioSvgPreviewRasterizer.TryRasterize(
            Encoding.UTF8.GetBytes(svg), null, null, null, null, null,
            diagnostics, "root-object-clip.svg", default, out OfficeRasterImage? image));
        OfficeRasterImage raster = Assert.IsType<OfficeRasterImage>(image);
        Assert.Equal(OfficeColor.Red, raster.GetPixel(25, 50));
        Assert.Equal(OfficeColor.Transparent, raster.GetPixel(75, 50));
        Assert.Empty(diagnostics);
    }

    [Fact]
    public void EmbeddedSvgPreviewRejectsExcessiveNestingWithoutRecursingToTheProcessStack() {
        const int depth = 512;
        string svg = "<svg xmlns='http://www.w3.org/2000/svg' width='10' height='10'>" +
                     string.Concat(Enumerable.Repeat("<g>", depth)) +
                     "<rect width='10' height='10' fill='red'/>" +
                     string.Concat(Enumerable.Repeat("</g>", depth)) +
                     "</svg>";
        var diagnostics = new List<OfficeDiagnostic>();

        bool rendered = VisioSvgPreviewRasterizer.TryRasterize(
            Encoding.UTF8.GetBytes(svg),
            imageResolver: null,
            outlineFont: null,
            fonts: null,
            textShapingProvider: null,
            textShapingLanguage: null,
            diagnosticSink: diagnostics,
            diagnosticSource: "nested.svg",
            cancellationToken: default,
            out OfficeRasterImage? image);

        Assert.False(rendered);
        Assert.Null(image);
        Assert.Contains(diagnostics, diagnostic =>
            diagnostic.Code == OfficeImageExportDiagnosticCodes.SourceSvgPreviewLoss &&
            diagnostic.LossKind == OfficeConversionLossKind.Omission);
    }

    [Fact]
    public void EmbeddedSvgPreviewBoundsAuxiliaryRecursiveWalkers() {
        const int depth = 512;
        string nestedText = "<svg xmlns='http://www.w3.org/2000/svg' width='10' height='10'><text x='1' y='5'>" +
                            string.Concat(Enumerable.Repeat("<tspan>", depth)) + "x" +
                            string.Concat(Enumerable.Repeat("</tspan>", depth)) + "</text></svg>";
        string nestedClip = "<svg xmlns='http://www.w3.org/2000/svg' width='10' height='10'><defs><clipPath id='c'>" +
                            string.Concat(Enumerable.Repeat("<g>", depth)) + "<rect width='10' height='10'/>" +
                            string.Concat(Enumerable.Repeat("</g>", depth)) +
                            "</clipPath></defs><rect width='10' height='10' clip-path='url(#c)'/></svg>";
        var gradient = new StringBuilder("<svg xmlns='http://www.w3.org/2000/svg' xmlns:xlink='http://www.w3.org/1999/xlink' width='10' height='10'><defs><linearGradient id='g0' x1='0'><stop offset='0' stop-color='red'/></linearGradient>");
        for (int index = 1; index <= depth; index++) {
            gradient.Append("<linearGradient id='g").Append(index).Append("' xlink:href='#g").Append(index - 1).Append("'");
            if (index == depth) {
                gradient.Append("><stop offset='0' stop-color='red'/><stop offset='1' stop-color='blue'/></linearGradient>");
            } else {
                gradient.Append("/>");
            }
        }
        gradient.Append("</defs><rect width='10' height='10' fill='url(#g").Append(depth).Append(")'/></svg>");

        foreach ((string Name, string Svg) scenario in new[] {
            ("text", nestedText),
            ("clip", nestedClip),
            ("gradient", gradient.ToString())
        }) {
            var diagnostics = new List<OfficeDiagnostic>();
            bool rendered = VisioSvgPreviewRasterizer.TryRasterize(
                Encoding.UTF8.GetBytes(scenario.Svg), null, null, null, null, null,
                diagnostics, "recursive.svg", default, out OfficeRasterImage? image);

            Assert.False(rendered, scenario.Name);
            Assert.Null(image);
            Assert.Contains(diagnostics, diagnostic =>
                diagnostic.Code == OfficeImageExportDiagnosticCodes.SourceSvgPreviewLoss &&
                diagnostic.LossKind == OfficeConversionLossKind.Omission);
        }
    }

    [Fact]
    public void EmbeddedSvgPreviewBoundsAggregateCssSelectorEvaluation() {
        var svg = new StringBuilder("<svg xmlns='http://www.w3.org/2000/svg' width='10' height='10'><style>");
        for (int index = 0; index < 400; index++) {
            svg.Append("[data-effect-").Append(index).Append("] { filter:url(#f); }");
        }
        svg.Append("</style>");
        for (int index = 0; index < 300; index++) {
            svg.Append("<rect width='1' height='1'/>");
        }
        svg.Append("</svg>");
        var diagnostics = new List<OfficeDiagnostic>();

        Assert.False(VisioSvgPreviewRasterizer.TryRasterize(
            Encoding.UTF8.GetBytes(svg.ToString()), null, null, null, null, null,
            diagnostics, "selector-budget.svg", default, out OfficeRasterImage? image));
        Assert.Null(image);
        Assert.Contains(diagnostics, diagnostic =>
            diagnostic.Code == OfficeImageExportDiagnosticCodes.SourceSvgPreviewLoss &&
            diagnostic.LossKind == OfficeConversionLossKind.Omission);
    }

    [Fact]
    public void EmbeddedSvgPreviewBoundsStylesheetParsingBeforeBuildingRuleObjects() {
        var svg = new StringBuilder("<svg xmlns='http://www.w3.org/2000/svg' width='10' height='10'><style>");
        for (int index = 0; index <= 10000; index++) {
            svg.Append(".rule").Append(index).Append("{fill:red}");
        }
        svg.Append("</style><rect class='rule0' width='10' height='10'/></svg>");
        var diagnostics = new List<OfficeDiagnostic>();

        Assert.False(VisioSvgPreviewRasterizer.TryRasterize(
            Encoding.UTF8.GetBytes(svg.ToString()), null, null, null, null, null,
            diagnostics, "stylesheet-budget.svg", default, out OfficeRasterImage? image));
        Assert.Null(image);
        Assert.Contains(diagnostics, diagnostic =>
            diagnostic.Code == OfficeImageExportDiagnosticCodes.SourceSvgPreviewLoss &&
            diagnostic.LossKind == OfficeConversionLossKind.Omission);
    }

    [Fact]
    public void EmbeddedSvgPreviewBoundsNestedConditionalRules() {
        var css = new StringBuilder();
        for (int index = 0; index < 66; index++) css.Append("@media screen{");
        css.Append("rect{fill:red}");
        for (int index = 0; index < 66; index++) css.Append('}');
        string svg = "<svg xmlns='http://www.w3.org/2000/svg' width='10' height='10'><style>" +
                     css + "</style><rect width='10' height='10'/></svg>";
        var diagnostics = new List<OfficeDiagnostic>();

        Assert.False(VisioSvgPreviewRasterizer.TryRasterize(
            Encoding.UTF8.GetBytes(svg), null, null, null, null, null,
            diagnostics, "nested-stylesheet.svg", default, out OfficeRasterImage? image));
        Assert.Null(image);
        Assert.Contains(diagnostics, diagnostic =>
            diagnostic.Code == OfficeImageExportDiagnosticCodes.SourceSvgPreviewLoss &&
            diagnostic.LossKind == OfficeConversionLossKind.Omission);
    }

    [Fact]
    public void EmbeddedSvgPreviewCountsClipPathNodesAgainstTheElementBudget() {
        var svg = new StringBuilder("<svg xmlns='http://www.w3.org/2000/svg' width='10' height='10'><defs><clipPath id='c'>");
        for (int index = 0; index <= 100000; index++) svg.Append("<g/>");
        svg.Append("</clipPath></defs><rect width='10' height='10' clip-path='url(#c)'/></svg>");
        var diagnostics = new List<OfficeDiagnostic>();

        Assert.False(VisioSvgPreviewRasterizer.TryRasterize(
            Encoding.UTF8.GetBytes(svg.ToString()), null, null, null, null, null,
            diagnostics, "clip-budget.svg", default, out OfficeRasterImage? image));
        Assert.Null(image);
        Assert.Contains(diagnostics, diagnostic =>
            diagnostic.Code == OfficeImageExportDiagnosticCodes.SourceSvgPreviewLoss &&
            diagnostic.LossKind == OfficeConversionLossKind.Omission);
    }

    [Fact]
    public void EmbeddedSvgPreviewReportsUnsupportedVisualEffects() {
        const string svg = "<svg xmlns='http://www.w3.org/2000/svg' width='10' height='10'>" +
                           "<rect width='10' height='10' fill='red' filter='url(#blur)'/>" +
                           "</svg>";
        var diagnostics = new List<OfficeDiagnostic>();

        bool rendered = VisioSvgPreviewRasterizer.TryRasterize(
            Encoding.UTF8.GetBytes(svg),
            imageResolver: null,
            outlineFont: null,
            fonts: null,
            textShapingProvider: null,
            textShapingLanguage: null,
            diagnosticSink: diagnostics,
            diagnosticSource: "effect.svg",
            cancellationToken: default,
            out OfficeRasterImage? image);

        Assert.True(rendered);
        Assert.NotNull(image);
        Assert.Contains(diagnostics, diagnostic =>
            diagnostic.Code == OfficeImageExportDiagnosticCodes.SourceSvgPreviewLoss &&
            diagnostic.LossKind == OfficeConversionLossKind.Approximation);
    }

    [Theory]
    [InlineData("style='filter:url(#blur)'")]
    [InlineData("mask='url(#mask)'")]
    [InlineData("class='blur'")]
    public void EmbeddedSvgPreviewReportsTextSpanVisualEffects(string textSpanAttributes) {
        string style = textSpanAttributes.Contains("class=", StringComparison.Ordinal)
            ? "<style>.blur { filter:url(#blur); }</style>"
            : string.Empty;
        string svg = "<svg xmlns='http://www.w3.org/2000/svg' width='10' height='10'>" + style +
                     "<text x='1' y='5'><tspan " + textSpanAttributes + ">x</tspan></text></svg>";
        var diagnostics = new List<OfficeDiagnostic>();

        Assert.True(VisioSvgPreviewRasterizer.TryRasterize(
            Encoding.UTF8.GetBytes(svg), null, null, null, null, null,
            diagnostics, "tspan-effect.svg", default, out OfficeRasterImage? image));
        Assert.NotNull(image);
        Assert.Contains(diagnostics, diagnostic =>
            diagnostic.Code == OfficeImageExportDiagnosticCodes.SourceSvgPreviewLoss &&
            diagnostic.LossKind == OfficeConversionLossKind.Approximation);
    }

    [Fact]
    public void EmbeddedSvgPreviewCountsSiblingTextSpansAgainstTheElementBudget() {
        var svg = new StringBuilder("<svg xmlns='http://www.w3.org/2000/svg' width='10' height='10'><text x='1' y='5'>");
        for (int index = 0; index < 100001; index++) svg.Append("<tspan>x</tspan>");
        svg.Append("</text></svg>");
        var diagnostics = new List<OfficeDiagnostic>();

        Assert.False(VisioSvgPreviewRasterizer.TryRasterize(
            Encoding.UTF8.GetBytes(svg.ToString()), null, null, null, null, null,
            diagnostics, "wide-text.svg", default, out OfficeRasterImage? image));
        Assert.Null(image);
        Assert.Contains(diagnostics, diagnostic =>
            diagnostic.Code == OfficeImageExportDiagnosticCodes.SourceSvgPreviewLoss &&
            diagnostic.LossKind == OfficeConversionLossKind.Omission);
    }

    [Fact]
    public void EmbeddedSvgPreviewReportsUnsupportedTextChildren() {
        const string svg = "<svg xmlns='http://www.w3.org/2000/svg' width='10' height='10'>" +
                           "<text><textPath href='#path'>unsupported</textPath></text></svg>";
        var diagnostics = new List<OfficeDiagnostic>();

        Assert.False(VisioSvgPreviewRasterizer.TryRasterize(
            Encoding.UTF8.GetBytes(svg), null, null, null, null, null,
            diagnostics, "text-path.svg", default, out _));
        Assert.Contains(diagnostics, diagnostic =>
            diagnostic.Code == OfficeImageExportDiagnosticCodes.SourceSvgPreviewLoss &&
            diagnostic.LossKind == OfficeConversionLossKind.Approximation);
    }

    [Fact]
    public void EmbeddedSvgPreviewTreatsTextAnchorsAsSupportedContainers() {
        const string svg = "<svg xmlns='http://www.w3.org/2000/svg' width='10' height='10'>" +
                           "<text x='1' y='5'><a href='https://example.test/'><tspan>x</tspan></a></text></svg>";
        var diagnostics = new List<OfficeDiagnostic>();

        Assert.True(VisioSvgPreviewRasterizer.TryRasterize(
            Encoding.UTF8.GetBytes(svg), null, null, null, null, null,
            diagnostics, "text-anchor.svg", default, out OfficeRasterImage? image));
        Assert.NotNull(image);
        Assert.DoesNotContain(diagnostics, diagnostic =>
            diagnostic.Code == OfficeImageExportDiagnosticCodes.SourceSvgPreviewLoss);
    }

    [Theory]
    [InlineData("", "style='mask:url(#mask)'")]
    [InlineData("<style>.blur { filter: url(#blur); }</style>", "class='blur'")]
    [InlineData("<style>svg rect { filter: url(#blur); }</style>", "")]
    [InlineData("<style>svg > rect { mask: url(#mask); }</style>", "")]
    [InlineData("<style>* { filter: url(#blur); }</style>", "")]
    [InlineData("<style>[data-effect] { mask: url(#mask); }</style>", "data-effect='true'")]
    [InlineData("<style>[data-mode=\"on\" i] { filter: url(#blur); }</style>", "data-mode='ON'")]
    [InlineData("<style>@media all { .target { filter: url(#blur); } }</style>", "class='target'")]
    [InlineData("<style>rect:last-child { filter: url(#blur); }</style>", "")]
    [InlineData("<style>.maybe:nth-child(2) { filter: url(#blur); }</style>", "class='maybe'")]
    [InlineData("<style>.maybe:nth-child(2) { clip-path:url(#clip); }</style>", "class='maybe'")]
    [InlineData("<style>#target { filter:url(#blur); } .c.c.c.c.c.c.c.c.c.c { filter:none; }</style>", "id='target' class='c'")]
    public void EmbeddedSvgPreviewReportsCssVisualEffects(string styleDefinition, string rectangleAttributes) {
        string svg = "<svg xmlns='http://www.w3.org/2000/svg' width='10' height='10'>" +
                     styleDefinition + "<rect width='10' height='10' fill='red' " + rectangleAttributes + "/></svg>";
        var diagnostics = new List<OfficeDiagnostic>();

        Assert.True(VisioSvgPreviewRasterizer.TryRasterize(
            Encoding.UTF8.GetBytes(svg), null, null, null, null, null,
            diagnostics, "css-effect.svg", default, out OfficeRasterImage? image));
        Assert.NotNull(image);
        Assert.Contains(diagnostics, diagnostic =>
            diagnostic.Code == OfficeImageExportDiagnosticCodes.SourceSvgPreviewLoss &&
            diagnostic.LossKind == OfficeConversionLossKind.Approximation);
    }

    [Fact]
    public void EmbeddedSvgPreviewDoesNotReportEffectsFromUnmatchedCssSelectors() {
        const string svg = "<svg xmlns='http://www.w3.org/2000/svg' width='10' height='10'>" +
                           "<style>.unused { filter: url(#blur); } [data-unused] { mask: url(#mask); }</style>" +
                           "<rect width='10' height='10' fill='red'/></svg>";
        var diagnostics = new List<OfficeDiagnostic>();

        Assert.True(VisioSvgPreviewRasterizer.TryRasterize(
            Encoding.UTF8.GetBytes(svg), null, null, null, null, null,
            diagnostics, "unused-css-effect.svg", default, out OfficeRasterImage? image));
        Assert.NotNull(image);
        Assert.DoesNotContain(diagnostics, diagnostic =>
            diagnostic.Code == OfficeImageExportDiagnosticCodes.SourceSvgPreviewLoss &&
            diagnostic.LossKind == OfficeConversionLossKind.Approximation);
    }

    [Fact]
    public void EmbeddedSvgPreviewDoesNotMatchNamespacedAttributesWithUnprefixedSelectors() {
        const string svg = "<svg xmlns='http://www.w3.org/2000/svg' " +
                           "xmlns:xlink='http://www.w3.org/1999/xlink' width='10' height='10'>" +
                           "<style>[href] { filter: url(#blur); }</style>" +
                           "<rect xlink:href='#source' width='10' height='10' fill='red'/></svg>";
        var diagnostics = new List<OfficeDiagnostic>();

        Assert.True(VisioSvgPreviewRasterizer.TryRasterize(
            Encoding.UTF8.GetBytes(svg), null, null, null, null, null,
            diagnostics, "namespaced-attribute.svg", default, out OfficeRasterImage? image));
        Assert.NotNull(image);
        Assert.DoesNotContain(diagnostics, diagnostic =>
            diagnostic.Code == OfficeImageExportDiagnosticCodes.SourceSvgPreviewLoss &&
            diagnostic.LossKind == OfficeConversionLossKind.Approximation);
    }

    [Theory]
    [InlineData("@media print")]
    [InlineData("@starting-style")]
    public void EmbeddedSvgPreviewDoesNotApplyKnownInactiveConditionalRules(string conditionalRule) {
        string svg = "<svg xmlns='http://www.w3.org/2000/svg' width='10' height='10'><style>" +
                     conditionalRule + " { rect { display:none; } }</style>" +
                     "<rect width='10' height='10' fill='red'/></svg>";

        Assert.True(VisioSvgPreviewRasterizer.TryRasterize(
            Encoding.UTF8.GetBytes(svg), null, null, null, null, null,
            null, "inactive-conditional.svg", default, out OfficeRasterImage? image));
        Assert.Equal(OfficeColor.Red, Assert.IsType<OfficeRasterImage>(image).GetPixel(5, 5));
    }

    [Fact]
    public void EmbeddedSvgPreviewSkipsUnevaluatedConditionalRulesAndReportsLoss() {
        const string svg = "<svg xmlns='http://www.w3.org/2000/svg' width='10' height='10'>" +
                           "<style>@supports (display: grid) { rect { display:none; } }</style>" +
                           "<rect width='10' height='10' fill='red'/></svg>";
        var diagnostics = new List<OfficeDiagnostic>();

        Assert.True(VisioSvgPreviewRasterizer.TryRasterize(
            Encoding.UTF8.GetBytes(svg), null, null, null, null, null,
            diagnostics, "conditional.svg", default, out OfficeRasterImage? image));
        Assert.Equal(OfficeColor.Red, Assert.IsType<OfficeRasterImage>(image).GetPixel(5, 5));
        Assert.Contains(diagnostics, diagnostic =>
            diagnostic.Code == OfficeImageExportDiagnosticCodes.SourceSvgPreviewLoss &&
            diagnostic.LossKind == OfficeConversionLossKind.Approximation);
    }

    [Fact]
    public void EmbeddedSvgPreviewSkipsCascadeLayersAndReportsLoss() {
        const string svg = "<svg xmlns='http://www.w3.org/2000/svg' width='10' height='10'>" +
                           "<style>rect { fill:blue; } @layer themed { rect { fill:red; } }</style>" +
                           "<rect width='10' height='10'/></svg>";
        var diagnostics = new List<OfficeDiagnostic>();

        Assert.True(VisioSvgPreviewRasterizer.TryRasterize(
            Encoding.UTF8.GetBytes(svg), null, null, null, null, null,
            diagnostics, "cascade-layer.svg", default, out OfficeRasterImage? image));
        Assert.Equal(OfficeColor.Blue, Assert.IsType<OfficeRasterImage>(image).GetPixel(5, 5));
        Assert.Contains(diagnostics, diagnostic =>
            diagnostic.Code == OfficeImageExportDiagnosticCodes.SourceSvgPreviewLoss &&
            diagnostic.LossKind == OfficeConversionLossKind.Approximation);
    }

    [Theory]
    [InlineData("display='none'", false)]
    [InlineData("visibility='hidden'", false)]
    [InlineData("visibility='hidden'", true)]
    public void EmbeddedSvgPreviewAppliesRootDisplayAndVisibility(
        string rootAttribute,
        bool childOverridesVisibility) {
        string childAttribute = childOverridesVisibility ? "visibility='visible'" : string.Empty;
        string svg = "<svg xmlns='http://www.w3.org/2000/svg' width='10' height='10' " + rootAttribute + ">" +
                     "<rect width='10' height='10' fill='red' " + childAttribute + "/></svg>";

        bool rendered = VisioSvgPreviewRasterizer.TryRasterize(
            Encoding.UTF8.GetBytes(svg), null, null, null, null, null,
            null, "root-visibility.svg", default, out OfficeRasterImage? image);

        Assert.Equal(childOverridesVisibility, rendered);
        Assert.Equal(childOverridesVisibility, image != null);
    }

    [Theory]
    [InlineData(".blur", "class='Blur'")]
    [InlineData("RECT", "")]
    [InlineData("[DATA-effect]", "data-effect='true'")]
    public void EmbeddedSvgPreviewMatchesXmlSelectorsCaseSensitively(
        string selector,
        string rectangleAttributes) {
        string svg = "<svg xmlns='http://www.w3.org/2000/svg' width='10' height='10'>" +
                     "<style>" + selector + " { filter: url(#blur); }</style>" +
                     "<rect width='10' height='10' fill='red' " + rectangleAttributes + "/></svg>";
        var diagnostics = new List<OfficeDiagnostic>();

        Assert.True(VisioSvgPreviewRasterizer.TryRasterize(
            Encoding.UTF8.GetBytes(svg), null, null, null, null, null,
            diagnostics, "case-sensitive-selector.svg", default, out OfficeRasterImage? image));
        Assert.NotNull(image);
        Assert.DoesNotContain(diagnostics, diagnostic =>
            diagnostic.Code == OfficeImageExportDiagnosticCodes.SourceSvgPreviewLoss &&
            diagnostic.LossKind == OfficeConversionLossKind.Approximation);
    }

    [Theory]
    [InlineData(".hot", "class='Hot'")]
    [InlineData("RECT", "")]
    public void EmbeddedSvgPreviewAppliesPaintSelectorsCaseSensitively(
        string selector,
        string rectangleAttributes) {
        string svg = "<svg xmlns='http://www.w3.org/2000/svg' width='10' height='10'>" +
                     "<style>" + selector + " { fill: blue; }</style>" +
                     "<rect width='10' height='10' fill='red' " + rectangleAttributes + "/></svg>";

        Assert.True(VisioSvgPreviewRasterizer.TryRasterize(
            Encoding.UTF8.GetBytes(svg), null, null, null, null, null,
            null, "case-sensitive-paint.svg", default, out OfficeRasterImage? image));

        Assert.Equal(OfficeColor.Red, Assert.IsType<OfficeRasterImage>(image).GetPixel(5, 5));
    }

    [Theory]
    [InlineData("<style>.blur { filter:url(#blur); } .blur { filter:none; }</style>", "class='blur'")]
    [InlineData("<style>.blur { filter:url(#blur); }</style>", "class='blur' style='filter:none'")]
    [InlineData("<style>.blur { filter:none; }</style>", "class='blur' filter='url(#blur)'")]
    [InlineData("<style>.blur { filter:url(#blur) !important; }</style>", "class='blur' style='filter:none !important'")]
    [InlineData("", "style='filter:initial'")]
    [InlineData("", "style='mask:unset'")]
    [InlineData("", "style='filter:revert'")]
    [InlineData("", "style='mask:revert-layer'")]
    [InlineData("", "style='filter:inherit'")]
    [InlineData("<style>.maybe:nth-child(2) { filter:url(#blur); } #target { filter:none; }</style>", "id='target' class='maybe'")]
    public void EmbeddedSvgPreviewHonorsCssEffectOverrides(string styleDefinition, string rectangleAttributes) {
        string svg = "<svg xmlns='http://www.w3.org/2000/svg' width='10' height='10'>" +
                     styleDefinition + "<rect width='10' height='10' fill='red' " + rectangleAttributes + "/></svg>";
        var diagnostics = new List<OfficeDiagnostic>();

        Assert.True(VisioSvgPreviewRasterizer.TryRasterize(
            Encoding.UTF8.GetBytes(svg), null, null, null, null, null,
            diagnostics, "css-override.svg", default, out OfficeRasterImage? image));
        Assert.NotNull(image);
        Assert.DoesNotContain(diagnostics, diagnostic =>
            diagnostic.Code == OfficeImageExportDiagnosticCodes.SourceSvgPreviewLoss &&
            diagnostic.LossKind == OfficeConversionLossKind.Approximation);
    }

    [Theory]
    [InlineData("<style>.blur { filter:url(#blur)!important;filter:none; }</style>", "class='blur'")]
    [InlineData("", "style='filter:url(#blur)!important;filter:none'")]
    public void EmbeddedSvgPreviewPreservesImportantEffectsAcrossDuplicateDeclarations(
        string styleDefinition,
        string rectangleAttributes) {
        string svg = "<svg xmlns='http://www.w3.org/2000/svg' width='10' height='10'>" +
                     styleDefinition + "<rect width='10' height='10' fill='red' " + rectangleAttributes + "/></svg>";
        var diagnostics = new List<OfficeDiagnostic>();

        Assert.True(VisioSvgPreviewRasterizer.TryRasterize(
            Encoding.UTF8.GetBytes(svg), null, null, null, null, null,
            diagnostics, "css-important.svg", default, out OfficeRasterImage? image));
        Assert.NotNull(image);
        Assert.Contains(diagnostics, diagnostic =>
            diagnostic.Code == OfficeImageExportDiagnosticCodes.SourceSvgPreviewLoss &&
            diagnostic.LossKind == OfficeConversionLossKind.Approximation);
    }

    [Theory]
    [InlineData("none!important")]
    [InlineData("none ! important")]
    public void EmbeddedSvgPreviewKeepsImportantPriorityOutOfTheComputedCssValue(string importantValue) {
        string svg = "<svg xmlns='http://www.w3.org/2000/svg' width='10' height='10'>" +
                     "<style>.hidden{display:" + importantValue + "}.hidden{display:block}</style>" +
                     "<rect width='10' height='10' fill='red'/>" +
                     "<rect class='hidden' width='10' height='10' fill='blue'/></svg>";

        Assert.True(VisioSvgPreviewRasterizer.TryRasterize(
            Encoding.UTF8.GetBytes(svg), null, null, null, null, null,
            null, "important-value.svg", default, out OfficeRasterImage? image));

        Assert.Equal(OfficeColor.Red, Assert.IsType<OfficeRasterImage>(image).GetPixel(5, 5));
    }

    [Theory]
    [InlineData("", false)]
    [InlineData("visibility='visible'", true)]
    public void EmbeddedSvgPreviewReportsHiddenContainerEffectsOnlyWhenDescendantsRender(
        string childAttributes,
        bool expectsDiagnostic) {
        string svg = "<svg xmlns='http://www.w3.org/2000/svg' width='10' height='10'>" +
                     "<rect width='1' height='1' fill='blue'/>" +
                     "<g visibility='hidden' filter='url(#blur)'>" +
                     "<rect width='10' height='10' fill='red' " + childAttributes + "/></g></svg>";
        var diagnostics = new List<OfficeDiagnostic>();

        Assert.True(VisioSvgPreviewRasterizer.TryRasterize(
            Encoding.UTF8.GetBytes(svg), null, null, null, null, null,
            diagnostics, "hidden-container-effect.svg", default, out OfficeRasterImage? image));
        Assert.NotNull(image);
        Assert.Equal(expectsDiagnostic, diagnostics.Any(diagnostic =>
            diagnostic.Code == OfficeImageExportDiagnosticCodes.SourceSvgPreviewLoss &&
            diagnostic.LossKind == OfficeConversionLossKind.Approximation));
    }

    [Fact]
    public void EmbeddedSvgPreviewIgnoresNonvisualMetadata() {
        const string svg = "<svg xmlns='http://www.w3.org/2000/svg' width='10' height='10'>" +
                           "<metadata><producer>OfficeIMO</producer></metadata>" +
                           "<rect width='10' height='10' fill='red'/></svg>";
        var diagnostics = new List<OfficeDiagnostic>();

        Assert.True(VisioSvgPreviewRasterizer.TryRasterize(
            Encoding.UTF8.GetBytes(svg), null, null, null, null, null,
            diagnostics, "metadata.svg", default, out OfficeRasterImage? image));
        Assert.NotNull(image);
        Assert.DoesNotContain(diagnostics, diagnostic =>
            diagnostic.Code == OfficeImageExportDiagnosticCodes.SourceSvgPreviewLoss);
    }

    [Fact]
    public void EmbeddedSvgPreviewReportsLossWhenOnlyUnsupportedContentIsVisible() {
        const string svg = "<svg xmlns='http://www.w3.org/2000/svg' width='10' height='10'>" +
                           "<foreignObject width='10' height='10'/></svg>";
        var diagnostics = new List<OfficeDiagnostic>();

        Assert.False(VisioSvgPreviewRasterizer.TryRasterize(
            Encoding.UTF8.GetBytes(svg), null, null, null, null, null,
            diagnostics, "unsupported-only.svg", default, out _));
        Assert.Contains(diagnostics, diagnostic =>
            diagnostic.Code == OfficeImageExportDiagnosticCodes.SourceSvgPreviewLoss &&
            diagnostic.LossKind == OfficeConversionLossKind.Approximation);
    }

    [Fact]
    public void EmbeddedSvgPreviewTreatsAnchorContainersAsSupportedGroups() {
        const string svg = "<svg xmlns='http://www.w3.org/2000/svg' width='10' height='10'>" +
                           "<a href='https://example.test/'><rect width='10' height='10' fill='red'/></a></svg>";
        var diagnostics = new List<OfficeDiagnostic>();

        Assert.True(VisioSvgPreviewRasterizer.TryRasterize(
            Encoding.UTF8.GetBytes(svg), null, null, null, null, null,
            diagnostics, "anchor.svg", default, out OfficeRasterImage? image));
        Assert.NotNull(image);
        Assert.DoesNotContain(diagnostics, diagnostic =>
            diagnostic.Code == OfficeImageExportDiagnosticCodes.SourceSvgPreviewLoss);
    }

    [Fact]
    public void RetainedSvgApiUsesCanonicalDimensionValidation() {
        using MemoryStream package = new();
        VisioDocument document = VisioDocument.Create(package);
        VisioPage page = document.AddPage("Bounds").Size(OfficeLength.Inches(2), OfficeLength.Inches(1));
        page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, page.DefaultUnit)), "Bounds");

        string highResolutionSvg = page.ToSvgText(new VisioImageExportOptions { Scale = 65536D / 96D });
        Assert.Contains("<svg", highResolutionSvg, StringComparison.Ordinal);

        Assert.Throws<ArgumentOutOfRangeException>(() =>
            page.ToSvgText(new VisioImageExportOptions { Scale = double.MaxValue / 96D }));
    }

    [Fact]
    public async System.Threading.Tasks.Task SaveAsImageAsync_CancellationDoesNotMutateCallerOptions() {
        using MemoryStream package = new();
        VisioDocument document = VisioDocument.Create(package);
        VisioPage page = document.AddPage("Reusable options").Size(OfficeLength.Inches(2), OfficeLength.Inches(1));
        page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1.5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.6, page.DefaultUnit)), "Reusable");
        var options = new VisioImageExportOptions { Format = OfficeImageExportFormat.Svg };
        using var cancellation = new System.Threading.CancellationTokenSource();
        cancellation.Cancel();
        using var output = new MemoryStream();

        await Assert.ThrowsAnyAsync<OperationCanceledException>(() =>
            page.SaveAsImageAsync(output, options, cancellation.Token));

        string svg = System.Text.Encoding.UTF8.GetString(page.ToImage(options).Bytes);
        Assert.Contains("Reusable", svg, StringComparison.Ordinal);
    }

    [Fact]
    public void DirectImageExportEnforcesRenderTimeout() {
        using MemoryStream package = new();
        VisioDocument document = VisioDocument.Create(package);
        VisioPage page = document.AddPage("Deadline").Size(OfficeLength.Inches(2), OfficeLength.Inches(1));
        var options = new VisioImageExportOptions { RenderTimeout = TimeSpan.FromTicks(1) };

        Assert.Throws<OfficeImageExportTimeoutException>(() =>
            page.ToImage(options.WithFormat(OfficeImageExportFormat.Svg)));
    }

    [Theory]
    [InlineData(OfficeImageExportFormat.Png)]
    [InlineData(OfficeImageExportFormat.Jpeg)]
    [InlineData(OfficeImageExportFormat.Tiff)]
    [InlineData(OfficeImageExportFormat.Svg)]
    [InlineData(OfficeImageExportFormat.Webp)]
    public void PageExport_EncodesEverySharedImageFormat(OfficeImageExportFormat format) {
        using MemoryStream package = new();
        VisioDocument document = VisioDocument.Create(package);
        VisioPage page = document.AddPage("Formats").Size(OfficeLength.Inches(2), OfficeLength.Inches(1));
        page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1.2, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, page.DefaultUnit)), "Format marker");
        var options = new VisioImageExportOptions { Scale = 0.5D, Supersampling = 1 };

        OfficeImageExportResult result = page.ToImage(options.WithFormat(format));

        Assert.Equal(format, result.Format);
        Assert.Equal(96, result.Width);
        Assert.Equal(48, result.Height);
        if (format == OfficeImageExportFormat.Svg) {
            Assert.Contains("<svg", Encoding.UTF8.GetString(result.Bytes), StringComparison.Ordinal);
        } else {
            Assert.Equal(format.GetContentType(), OfficeImageReader.Identify(result.Bytes).ContentType);
        }
    }

    [Fact]
    public void PageFitWithinAndConnectorOptionsApplyToRasterAndSvg() {
        using MemoryStream package = new();
        VisioDocument document = VisioDocument.Create(package);
        VisioPage page = document.AddPage("Bounded").Size(OfficeLength.Inches(4), OfficeLength.Inches(2));
        page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, page.DefaultUnit)), "Bounded");

        var imageOptions2 = new VisioImageExportOptions();
        imageOptions2.Scale = 2D;
        imageOptions2.MaxOutputWidth = 240;
        imageOptions2.MaxOutputHeight = 240;
        imageOptions2.Content &= ~VisioImageContent.ConnectorLabels;
        imageOptions2.Format = OfficeImageExportFormat.Png;
        OfficeImageExportResult png = page.ToImage(imageOptions2);
        var imageOptions3 = new VisioImageExportOptions();
        imageOptions3.Scale = 2D;
        imageOptions3.MaxOutputWidth = 240;
        imageOptions3.MaxOutputHeight = 240;
        imageOptions3.ResolveConnectorLabelOverlaps = false;
        imageOptions3.Format = OfficeImageExportFormat.Svg;
        OfficeImageExportResult svg = page.ToImage(imageOptions3);

        Assert.Equal((240, 120), (png.Width, png.Height));
        Assert.Equal((png.Width, png.Height), (svg.Width, svg.Height));
    }

    [Fact]
    public void DocumentBatchExport_SelectsPagesAndSavesPortableResults() {
        using MemoryStream package = new();
        VisioDocument document = VisioDocument.Create(package);
        document.AddPage("First").Size(OfficeLength.Inches(2), OfficeLength.Inches(1)).AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, VisioMeasurementUnit.Inches)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, VisioMeasurementUnit.Inches)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, VisioMeasurementUnit.Inches)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, VisioMeasurementUnit.Inches)), "One");
        document.AddPage("Second").Size(OfficeLength.Inches(2), OfficeLength.Inches(1)).AddEllipseAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, VisioMeasurementUnit.Inches)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, VisioMeasurementUnit.Inches)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, VisioMeasurementUnit.Inches)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, VisioMeasurementUnit.Inches)), "Two");
        string folder = Path.Combine(Path.GetTempPath(), "OfficeIMO-" + Guid.NewGuid().ToString("N"));
        try {
            var imageOptions4 = new VisioImageExportOptions();
            imageOptions4.PageSelector = OfficePageSelector.Parse("Second");
            imageOptions4.Scale = 0.5D;
            imageOptions4.Format = OfficeImageExportFormat.Webp;
            OfficeConversionReport report = document.SaveAsImages(folder, imageOptions4);

            Assert.Equal(1, report.ItemsWritten);
            byte[] bytes = File.ReadAllBytes(Path.Combine(folder, "Second.webp"));
            Assert.Equal("image/webp", OfficeImageReader.Identify(bytes).ContentType);
            Assert.True(File.Exists(Path.Combine(folder, "Second.webp")));
        } finally {
            if (Directory.Exists(folder)) Directory.Delete(folder, recursive: true);
        }
    }

    [Fact]
    public void DocumentImage_SelectsOnePageByNameAndRejectsSettingsItCannotHonour() {
        using MemoryStream package = new();
        VisioDocument document = VisioDocument.Create(package);
        document.AddPage("First").Size(OfficeLength.Inches(2), OfficeLength.Inches(1));
        document.AddPage("Second").Size(OfficeLength.Inches(3), OfficeLength.Inches(1));
        var options = new VisioImageExportOptions { Format = OfficeImageExportFormat.Svg, PageSelector = OfficePageSelector.Parse("second") };

        OfficeImageExportResult result = document.ToImage(options);

        Assert.Equal(("Second", 288), (result.Name, result.Width));
        Assert.Throws<ArgumentException>(() => document.ToImage(new VisioImageExportOptions {
            Format = OfficeImageExportFormat.Svg, PageSelector = OfficePageSelector.Parse("First,Second")
        }));
        Assert.Throws<ArgumentException>(() => document.Pages[0].ToImage(options));
        Assert.Throws<ArgumentException>(() => document.ToImage(new VisioImageExportOptions {
            Format = OfficeImageExportFormat.Svg, SvgTextAsPaths = true
        }));
    }

    [Fact]
    public void DocumentAndPageConversion_ProducesRequestedRasterFormats() {
        using MemoryStream package = new();
        VisioDocument document = VisioDocument.Create(package);
        VisioPage page = document.AddPage("Convenience").Size(OfficeLength.Inches(2), OfficeLength.Inches(1));
        page.AddDiamondAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.6, page.DefaultUnit)), "Choice");
        var options = new VisioImageExportOptions { Scale = 0.5D, Supersampling = 1 };

        Assert.Equal("image/jpeg", OfficeImageReader.Identify(page.ToImage(new VisioImageExportOptions { Format = OfficeImageExportFormat.Jpeg, Scale = options.Scale, Supersampling = options.Supersampling }).Bytes).ContentType);
        Assert.Equal("image/tiff", OfficeImageReader.Identify(document.ToImage(new VisioImageExportOptions { Format = OfficeImageExportFormat.Tiff, Scale = options.Scale, Supersampling = options.Supersampling }).Bytes).ContentType);
        Assert.Equal("image/webp", OfficeImageReader.Identify(page.ToImage(new VisioImageExportOptions { Format = OfficeImageExportFormat.Webp, Scale = options.Scale, Supersampling = options.Supersampling }).Bytes).ContentType);
        var imageOptions5 = new VisioImageExportOptions();
        imageOptions5.Scale = 0.5D;
        imageOptions5.Format = OfficeImageExportFormat.Svg;
        Assert.Equal(OfficeImageExportFormat.Svg, document.ToImage(imageOptions5).Format);
    }

    [Fact]
    public void RasterExport_ReducesScaleWithAVisibleDiagnosticInsteadOfOverAllocating() {
        using MemoryStream package = new();
        VisioDocument document = VisioDocument.Create(package);
        VisioPage page = document.AddPage("Large").Size(OfficeLength.Inches(100), OfficeLength.Inches(100));
        page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(50, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(50, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(80, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(80, page.DefaultUnit)), "Large");
        var options = new VisioImageExportOptions {
            Scale = 1D,
            Supersampling = 1,
            MaxRasterPixels = 10_000L
        };

        OfficeImageExportResult result = page.ToImage(options.WithFormat(OfficeImageExportFormat.Png));

        Assert.True((long)result.Width * result.Height <= options.MaxRasterPixels);
        Assert.Contains(result.Diagnostics, diagnostic => diagnostic.Code == OfficeImageExportDiagnosticCodes.RasterScaleReduced);
    }

    [Fact]
    public void ImageExportOptions_CloneRasterSettingsAcrossDocumentSelection() {
        using MemoryStream package = new();
        VisioDocument document = VisioDocument.Create(package);
        document.AddPage("Options").Size(OfficeLength.Inches(2), OfficeLength.Inches(1)).AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, VisioMeasurementUnit.Inches)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, VisioMeasurementUnit.Inches)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, VisioMeasurementUnit.Inches)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, VisioMeasurementUnit.Inches)), "Options");
        var options = new VisioImageExportOptions { Scale = 0.5D, Supersampling = 1 };
        options.RasterEncoding.Jpeg.Quality = 67;
        options.RasterEncoding.Jpeg.Progressive = true;

        OfficeImageExportResult result = document.ToImage(options.WithFormat(OfficeImageExportFormat.Jpeg));

        Assert.Equal("image/jpeg", OfficeImageReader.Identify(result.Bytes).ContentType);
        Assert.Contains((byte)0xC2, result.Bytes);
    }

    [Fact]
    public void SvgExport_RejectsOverflowingScaleBeforeRendering() {
        using MemoryStream package = new();
        VisioDocument document = VisioDocument.Create(package);
        VisioPage page = document.AddPage("Overflow").Size(OfficeLength.Inches(2), OfficeLength.Inches(1));
        var options = new VisioImageExportOptions { Scale = double.MaxValue };

        Assert.Throws<ArgumentOutOfRangeException>(() =>
            page.ToImage(options.WithFormat(OfficeImageExportFormat.Svg)));
    }

    [Fact]
    public void SharedFontsDriveVisioRasterAndAreEmbeddedInSvgWithoutSubstitution() {
        OfficeTrueTypeFont? font = OfficeTrueTypeFont.LoadDefaultOrNull();
        string? fontPath = font?.SourcePath;
        if (font == null || string.IsNullOrWhiteSpace(fontPath)) return;

        using MemoryStream package = new();
        VisioDocument document = VisioDocument.Create(package);
        VisioPage page = document.AddPage("Typography").Size(OfficeLength.Inches(3), OfficeLength.Inches(1.5));
        VisioShape shape = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1.5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.75, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2.4, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.7, page.DefaultUnit)), "Scoped Visio text");
        shape.TextStyle = new VisioTextStyle {
            FontFamily = "Scoped Visio",
            FontSize = OfficeLength.Points(18D)
        };
        var options = new VisioImageExportOptions {
            Supersampling = 1
        };
        options.Fonts.Add("Scoped Visio", File.ReadAllBytes(fontPath));

        OfficeImageExportResult png = page.ToImage(options.WithFormat(OfficeImageExportFormat.Png));
        OfficeImageExportResult svg = page.ToImage(options.WithFormat(OfficeImageExportFormat.Svg));
        string svgText = Encoding.UTF8.GetString(svg.Bytes);

        Assert.DoesNotContain(png.Diagnostics, diagnostic => diagnostic.Code == OfficeImageExportDiagnosticCodes.FontSubstituted);
        Assert.DoesNotContain(svg.Diagnostics, diagnostic => diagnostic.Code == OfficeImageExportDiagnosticCodes.FontSubstituted);
        Assert.Contains("@font-face{font-family:\"Scoped Visio\"", svgText, StringComparison.Ordinal);

        // A font whose licence forbids embedding is only named.
        byte[] restricted = File.ReadAllBytes(fontPath);
        int tables = restricted[4] << 8 | restricted[5];
        int os2 = Enumerable.Range(0, tables).Select(index => 12 + index * 16).First(entry => Encoding.ASCII.GetString(restricted, entry, 4) == "OS/2") + 8;
        int fsType = (restricted[os2] << 24 | restricted[os2 + 1] << 16 | restricted[os2 + 2] << 8 | restricted[os2 + 3]) + 8;
        restricted[fsType] = 0;
        restricted[fsType + 1] = 2;
        var restrictedOptions = new VisioImageExportOptions();
        restrictedOptions.Fonts.Add("Scoped Visio", restricted);
        string named = Encoding.UTF8.GetString(page.ToImage(restrictedOptions.WithFormat(OfficeImageExportFormat.Svg)).Bytes);
        Assert.DoesNotContain("@font-face", named, StringComparison.Ordinal);
        Assert.Contains(XElement.Parse(named).Descendants().Attributes("font-family"), family => family.Value.IndexOf("Scoped Visio", StringComparison.Ordinal) >= 0);
    }

    // Browsers draw small capitals from the capital letters of a font that has no smcp feature.
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void SmallCapsEmbedTheCapitalsTheyAreDrawnFrom(bool smallCaps) {
        using MemoryStream package = new();
        VisioPage page = VisioDocument.Create(package).AddPage("Caps").Size(OfficeLength.Inches(3), OfficeLength.Inches(1.5));
        VisioShape shape = page.AddRectangleAtPin(OfficeLength.Inches(1.5), OfficeLength.Inches(0.75), OfficeLength.Inches(2.4), OfficeLength.Inches(0.7), "stra\u00DFe");
        shape.TextStyle = new VisioTextStyle { FontFamily = "Caps", FontSize = OfficeLength.Points(18D), SmallCaps = smallCaps };
        var options = new VisioImageExportOptions();
        options.Fonts.Add("Caps", File.ReadAllBytes(Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.TestAssets", "Fonts", "OfficeIMOBaselineSans-Regular.ttf")));

        byte[] svg = page.ToImage(options.WithFormat(OfficeImageExportFormat.Svg)).Bytes;

        Assert.True(OfficeSvgDrawingReader.TryRead(svg, null, out OfficeDrawing? drawing, out _));
        OfficeFontFace face = Assert.Single(drawing!.Fonts.Faces);
        Assert.True(face.Covers("stra\u00DFe"));
        Assert.Equal(smallCaps, face.Covers("STRASSE"));
    }

    [Fact]
    public void DirectVisioExportAppliesFontLossPolicyBeforeReturning() {
        using MemoryStream package = new();
        VisioDocument document = VisioDocument.Create(package);
        VisioPage page = document.AddPage("Policy").Size(OfficeLength.Inches(2), OfficeLength.Inches(1));
        VisioShape shape = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1.5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.6, page.DefaultUnit)), "Policy");
        shape.TextStyle = new VisioTextStyle { FontFamily = "OfficeIMO Definitely Missing" };
        var options = new VisioImageExportOptions {
            Supersampling = 1,
            LossPolicy = OfficeLossPolicy.Fail
        };

        OfficeConversionException exception = Assert.Throws<OfficeConversionException>(
            () => page.ToImage(options.WithFormat(OfficeImageExportFormat.Png)));

        Assert.Contains(exception.Report.Diagnostics, diagnostic => diagnostic.Code == OfficeImageExportDiagnosticCodes.FontSubstituted);
    }

    [Theory]
    [InlineData(OfficeImageExportFormat.Png)]
    [InlineData(OfficeImageExportFormat.Svg)]
    public void PackagePreview_UsesCallerCodecThroughCanonicalExport(OfficeImageExportFormat format) {
        using MemoryStream package = new();
        VisioDocument document = VisioDocument.Create(package);
        VisioPage page = document.AddPage("CallerCodec").Size(OfficeLength.Inches(2), OfficeLength.Inches(1));
        AddCustomPreviewShape(page);
        var codec = new SolidImageCodec(OfficeColor.FromRgb(12, 90, 180));
        var options = new VisioImageExportOptions {
            Scale = 0.5D,
            Supersampling = 1,
            ImageCodec = codec
        };

        OfficeImageExportResult result = page.ToImage(options.WithFormat(format));

        Assert.Equal(1, codec.DecodeCalls);
        Assert.Contains(
            result.Diagnostics,
            diagnostic => diagnostic.Code == OfficeImageExportDiagnosticCodes.SourceImageDecodedByCallerCodec);
        Assert.DoesNotContain(
            result.Diagnostics,
            diagnostic => diagnostic.Code == OfficeImageExportDiagnosticCodes.SourceImageDecodeFallback);
        if (format == OfficeImageExportFormat.Svg) {
            Assert.Contains("data:image/png;base64,", Encoding.UTF8.GetString(result.Bytes), StringComparison.Ordinal);
        }
    }

    private static void AddCustomPreviewShape(VisioPage page) {
        VisioMaster master = new("custom-preview", "CustomPreview", new VisioShape("master-shape", OfficeLength.Inches(0), OfficeLength.Inches(0), OfficeLength.Inches(1), OfficeLength.Inches(1), string.Empty));
        master.RawMasterRelationships.Add(new VisioAssets.MasterRelationshipContent {
            Id = "rIdImage",
            Type = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
            Target = "../media/preview.custom",
            ContentType = "application/octet-stream",
            Extension = ".custom",
            Bytes = new byte[] { 1, 2, 3, 4 }
        });
        VisioShape shape = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.7, page.DefaultUnit)), string.Empty);
        shape.Master = master;
        shape.NameU = master.NameU;
        shape.SetUserCell("OfficeIMO.StencilPreviewImageRelationshipId", "rIdImage", "STR");
        shape.SetUserCell("OfficeIMO.StencilPreviewImageTarget", "../media/preview.custom", "STR");
    }

    private sealed class SolidImageCodec : IOfficeRasterImageCodec {
        private readonly OfficeColor _color;

        internal SolidImageCodec(OfficeColor color) {
            _color = color;
        }

        internal int DecodeCalls { get; private set; }

        public bool TryDecode(byte[] encodedBytes, string? contentType, out OfficeRasterImage? image) {
            DecodeCalls++;
            image = new OfficeRasterImage(2, 2, _color);
            return true;
        }
    }
}
