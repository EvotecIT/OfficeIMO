using OfficeIMO.Drawing;
using OfficeIMO.TestAssets;
using Xunit;

namespace OfficeIMO.Tests;

public partial class DrawingTests {
    [Fact]
    public void RasterCanvas_UsesOneCachedProviderRunForMeasurementAndPainting() {
        byte[] fontData = CreateMinimalTrueTypeFont(CreateFormat12Cmap('A'));
        var fonts = new OfficeFontFaceCollection().Add("Shaping Demo", fontData);
        var provider = new RasterMappingTextShapingProvider(
            new OfficeShapedGlyph(1, "A", 0, advanceWidth: 800, offsetX: 25, offsetY: 10));
        var canvas = new OfficeRasterCanvas(
            new OfficeRasterImage(120, 40, OfficeColor.White),
            font: null,
            fonts: fonts,
            textShapingProvider: provider,
            textShapingLanguage: "ar-SA");

        Assert.Equal(800D, canvas.MeasureText("A", 1000D, "Shaping Demo"));
        Assert.Equal(800D, canvas.MeasureText("A", 1000D, "Shaping Demo"));
        canvas.DrawTextLine(
            "A",
            0D,
            0D,
            24D,
            OfficeColor.Black,
            alignment: OfficeAlignment.Left,
            fontFamily: "Shaping Demo");

        OfficeTextShapingRequest request = Assert.Single(provider.Requests);
        Assert.Equal("A", request.Text);
        Assert.Equal("ar-SA", request.Language);
        Assert.Equal(OfficeTextDirection.LeftToRight, request.Direction);
        Assert.Equal(1000, request.UnitsPerEm);
        Assert.Equal(fontData, request.FontData);
    }

    [Fact]
    public void RasterCanvas_ProvidesAStableFontProgramCacheKeyAcrossCanvases() {
        byte[] fontData = ManagedTextShapingTestAssets.CreateFont('A');
        var fonts = new OfficeFontFaceCollection().Add("Shaping Cache", fontData);
        OfficeFontFace face = Assert.Single(fonts.Faces);
        var provider = new ManagedTextShapingTestAssets.RecordingProvider();
        var firstImage = new OfficeRasterImage(40, 20, OfficeColor.White);
        var secondImage = new OfficeRasterImage(40, 20, OfficeColor.White);
        var first = new OfficeRasterCanvas(firstImage, font: null, fonts: fonts, textShapingProvider: provider);
        var second = new OfficeRasterCanvas(secondImage, font: null, fonts: fonts, textShapingProvider: provider);

        double firstWidth = first.MeasureText("A", 12D, "Shaping Cache");
        first.DrawTextLine("A", 2D, 2D, 12D, OfficeColor.Black, alignment: OfficeAlignment.Left, fontFamily: "Shaping Cache");
        OfficeTextShapingRequest firstRequest = Assert.Single(provider.Requests);
        byte[] firstPixels = firstImage.GetPixels();
        byte[] firstPublicSnapshot = firstRequest.FontData;
        firstPublicSnapshot[0] ^= 0xff;

        double secondWidth = second.MeasureText("AA", 12D, "Shaping Cache");
        second.DrawTextLine("AA", 2D, 2D, 12D, OfficeColor.Black, alignment: OfficeAlignment.Left, fontFamily: "Shaping Cache");
        Assert.Equal(firstWidth * 2D, secondWidth);
        Assert.Equal(2, provider.Requests.Count);
        OfficeTextShapingRequest secondRequest = provider.Requests[1];
        byte[] secondPublicSnapshot = secondRequest.FontData;
        Array.Clear(secondPublicSnapshot, 0, secondPublicSnapshot.Length);

        Assert.All(provider.Requests, request => {
            Assert.Same(face.Program, request.FontProgramCacheKeyForShaping);
            Assert.Equal(fontData, request.FontData);
        });
        Assert.Equal(fontData, face.Program.GetFontDataForShaping());
        Assert.Equal(firstPixels, firstImage.GetPixels());
        Assert.Contains(firstImage.GetPixels(), channel => channel == 0);
        Assert.Contains(secondImage.GetPixels(), channel => channel == 0);
    }

    [Fact]
    public void RasterCanvas_NormalizesNegativeProviderAdvanceForLeftBasedLayout() {
        var fonts = new OfficeFontFaceCollection()
            .Add("RTL Demo", CreateMinimalTrueTypeFont(CreateFormat12Cmap(0x05D0)));
        var provider = new RasterMappingTextShapingProvider(
            new OfficeShapedGlyph(1, "\u05D0", 0, advanceWidth: -700));
        var canvas = new OfficeRasterCanvas(
            new OfficeRasterImage(80, 30),
            font: null,
            fonts: fonts,
            textShapingProvider: provider);

        Assert.Equal(700D, canvas.MeasureText("\u05D0", 1000D, "RTL Demo"));
        Assert.Equal(OfficeTextDirection.RightToLeft, Assert.Single(provider.Requests).Direction);
    }

    [Fact]
    public void ShapedTextRun_PositionsNegativeAdvanceGlyphsInsideMeasuredBounds() {
        OfficeTrueTypeFont? font = OfficeTrueTypeFont.LoadOrNull(
            ManagedTextShapingTestAssets.CreateFont(0x05D0));
        Assert.NotNull(font);
        OfficeTrueTypeFont.ShapedTextRun run = font!.CreateShapedTextRun(
            "\u05D0",
            new OfficeTextShapingResult(new[] {
                new OfficeShapedGlyph(1, "\u05D0", 0, advanceWidth: -500)
            }));
        const double originX = 10D;
        double measuredWidth = run.Measure(1000D);
        List<OfficePoint> points = run
            .GetContours(originX, 0D, 1000D)
            .SelectMany(contour => contour)
            .ToList();

        Assert.Equal(500D, measuredWidth);
        Assert.NotEmpty(points);
        Assert.True(points.Min(point => point.X) >= originX);
        Assert.True(points.Max(point => point.X) <= originX + measuredWidth);
    }

    [Fact]
    public void RasterCanvas_PaintsProviderSelectedGlyphContours() {
        var provider = new ManagedTextShapingTestAssets.RecordingProvider();
        var fonts = new OfficeFontFaceCollection().Add(
            ManagedTextShapingTestAssets.FamilyName,
            ManagedTextShapingTestAssets.CreateFont('A'));
        var image = new OfficeRasterImage(80, 40, OfficeColor.White);
        var canvas = new OfficeRasterCanvas(
            image,
            font: null,
            fonts: fonts,
            textShapingProvider: provider);

        canvas.DrawTextLine(
            "A",
            2D,
            2D,
            32D,
            OfficeColor.Black,
            fontFamily: ManagedTextShapingTestAssets.FamilyName);

        Assert.Contains(image.GetPixels(), channel => channel == 0);
        Assert.Single(provider.Requests);
    }

    [Fact]
    public void RasterCanvas_RejectsProviderGlyphsOutsideTheSelectedFont() {
        var fonts = new OfficeFontFaceCollection()
            .Add("Shaping Demo", CreateMinimalTrueTypeFont(CreateFormat12Cmap('A')));
        var provider = new RasterMappingTextShapingProvider(
            new OfficeShapedGlyph(99, "A", 0, advanceWidth: 500));
        var canvas = new OfficeRasterCanvas(
            new OfficeRasterImage(80, 30),
            font: null,
            fonts: fonts,
            textShapingProvider: provider);

        ArgumentException exception = Assert.Throws<ArgumentException>(
            () => canvas.MeasureText("A", 12D, "Shaping Demo"));
        Assert.Contains("outside the selected font glyph range", exception.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void RasterCanvas_ObservesCancellationBeforeHostTextShaping() {
        var fonts = new OfficeFontFaceCollection().Add(
            ManagedTextShapingTestAssets.FamilyName,
            ManagedTextShapingTestAssets.CreateFont('A'));
        var provider = new ManagedTextShapingTestAssets.RecordingProvider();
        using var cancellation = new CancellationTokenSource();
        cancellation.Cancel();
        var canvas = new OfficeRasterCanvas(
            new OfficeRasterImage(80, 30),
            font: null,
            fonts: fonts,
            textShapingProvider: provider,
            cancellationToken: cancellation.Token);

        Assert.Throws<OperationCanceledException>(
            () => canvas.MeasureText("A", 12D, ManagedTextShapingTestAssets.FamilyName));
        Assert.Empty(provider.Requests);
    }

    [Fact]
    public void RasterCanvas_IdentifiesTheSelectedTrueTypeCollectionFace() {
        byte[] collection = ManagedTextShapingTestAssets.CreateFontCollection('B');
        OfficeTrueTypeFont? font = OfficeTrueTypeFont.LoadOrNull(collection, 1);
        Assert.NotNull(font);
        var provider = new ManagedTextShapingTestAssets.RecordingProvider();
        var canvas = new OfficeRasterCanvas(
            new OfficeRasterImage(80, 30),
            font!,
            fonts: null,
            textShapingProvider: provider);

        canvas.MeasureText("B", 12D);

        OfficeTextShapingRequest request = Assert.Single(provider.Requests);
        Assert.Equal(1, request.FontCollectionIndex);
        Assert.Equal(collection, request.FontData);
    }

    [Fact]
    public void DrawingRasterRenderer_CarriesShapingIntoNestedEffectScenes() {
        byte[] fontData = CreateMinimalTrueTypeFont(CreateFormat12Cmap('A'));
        var nested = new OfficeDrawing(40D, 20D)
            .AddFont("Shaping Demo", fontData)
            .AddText("A", 0D, 0D, 40D, 20D, new OfficeFontInfo("Shaping Demo", 12D));
        var drawing = new OfficeDrawing(40D, 20D)
            .AddEffectDrawing(nested, OfficeTransform.Identity);
        var provider = new RasterMappingTextShapingProvider(
            new OfficeShapedGlyph(1, "A", 0, advanceWidth: 600));
        using var cancellation = new CancellationTokenSource();

        OfficeDrawingRasterRenderer.Render(drawing, new OfficeDrawingRasterRenderOptions {
            TextShapingProvider = provider,
            TextShapingLanguage = "en-US",
            CancellationToken = cancellation.Token
        });

        Assert.Contains(provider.Requests, request =>
            request.Text == "A" &&
            request.Language == "en-US" &&
            request.CancellationToken == cancellation.Token);
    }

    [Fact]
    public void DrawingRasterRenderer_UsesImportedAuthoredDirectionForPositionedText() {
        // Marks have no direction of their own, so only the authored one can make them run to the left.
        const string value = "!?";
        const string family = "Direction Contract";
        const string svg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 320 60'>"
            + "<text x='300' y='30' font-family='Direction Contract' font-size='18' fill='black' "
            + "direction='rtl' text-anchor='start'>!?</text></svg>";
        Assert.True(OfficeSvgDrawingReader.TryRead(
            System.Text.Encoding.UTF8.GetBytes(svg), options: null, out OfficeDrawing? drawing, out int unsupported));
        Assert.Equal(0, unsupported);
        drawing!.AddFont(family, ManagedTextShapingTestAssets.CreateFont('!', '?'));
        var provider = new RasterMappingTextShapingProvider(
            new OfficeTextShapingResult(
                new[] { new OfficeShapedGlyph(1, value, 0, advanceWidth: 700) },
                OfficeTextDirection.RightToLeft));

        OfficeDrawingRasterRenderer.Render(drawing, new OfficeDrawingRasterRenderOptions {
            TextShapingProvider = provider
        });

        Assert.Contains(provider.Requests, request =>
            request.Text == value && request.Direction == OfficeTextDirection.RightToLeft);
    }

    [Fact]
    public void ManagedFallback_ContextualizesArabicAndProducesVisualGlyphOrder() {
        OfficeManagedTextFallback fallback = OfficeManagedTextShaper.Resolve(
            "اب",
            OfficeTrueTypeFont.LoadOrNull(ManagedTextShapingTestAssets.CreateFont(
                0x0627,
                0x0628,
                0xFE8D,
                0xFE8F))!);

        Assert.True(fallback.Used);
        Assert.False(fallback.Incomplete);
        Assert.Equal("\uFE8F\uFE8D", fallback.Text);
        Assert.Equal("123 \uFE8F\uFE8D", OfficeManagedTextShaper.ToVisualOrder(
            OfficeArabicTextShaper.Shape("اب 123")));
    }

    [Fact]
    public void ManagedFallback_PreservesArabicIndicDigitOrder() {
        Assert.Equal(
            "١٢٣ با",
            OfficeManagedTextShaper.ToVisualOrder("اب ١٢٣"));
    }

    [Fact]
    public void RasterCanvas_ReportsIncompleteFallbackForIndicShaping() {
        var diagnostics = new List<OfficeDiagnostic>();
        var fonts = new OfficeFontFaceCollection().Add(
            ManagedTextShapingTestAssets.FamilyName,
            ManagedTextShapingTestAssets.CreateFont(0x0915, 0x093F));
        var canvas = new OfficeRasterCanvas(
            new OfficeRasterImage(120, 40, OfficeColor.White),
            font: null,
            fonts: fonts,
            diagnosticSink: diagnostics,
            diagnosticSource: "managed Devanagari test");

        canvas.MeasureText("कि", 18D, ManagedTextShapingTestAssets.FamilyName);

        OfficeDiagnostic diagnostic = Assert.Single(diagnostics);
        Assert.Equal(OfficeImageExportDiagnosticCodes.TextShapingFallback, diagnostic.Code);
        Assert.Contains("cannot provide complete", diagnostic.Message, StringComparison.Ordinal);
        Assert.Equal(OfficeConversionLossKind.Approximation, diagnostic.LossKind);
    }

    [Fact]
    public void RasterCanvasReportsIncompleteFallbackForUnresolvedVariationSelector() {
        var diagnostics = new List<OfficeDiagnostic>();
        var fonts = new OfficeFontFaceCollection().Add(
            ManagedTextShapingTestAssets.FamilyName,
            ManagedTextShapingTestAssets.CreateFont(0x2764));
        var canvas = new OfficeRasterCanvas(
            new OfficeRasterImage(120, 40, OfficeColor.White),
            font: OfficeTrueTypeFont.LoadOrNull(ManagedTextShapingTestAssets.CreateFont('A')),
            fonts: fonts,
            diagnosticSink: diagnostics,
            diagnosticSource: "variation-selector test");

        canvas.MeasureText("\u2764\uFE0F", 18D, ManagedTextShapingTestAssets.FamilyName);

        OfficeDiagnostic diagnostic = Assert.Single(diagnostics);
        Assert.Equal(OfficeImageExportDiagnosticCodes.TextShapingFallback, diagnostic.Code);
        Assert.Contains("cannot provide complete", diagnostic.Message, StringComparison.Ordinal);
        Assert.Equal(OfficeConversionLossKind.Approximation, diagnostic.LossKind);
    }

    [Fact]
    public void ManagedFallbackReportsIncompleteFallbackForZeroWidthJoinerSequence() {
        const string sequence = "\U0001F469\u200D\U0001F4BB";
        byte[] fontData = ManagedTextShapingTestAssets.CreateFont(0x1F469, 0x1F4BB);
        OfficeManagedTextFallback fallback = OfficeManagedTextShaper.Resolve(sequence, OfficeTrueTypeFont.LoadOrNull(fontData)!);
        OfficeTextShapingResult? managedResult = OfficeManagedTextShapingProvider.Instance.ShapeText(
            new OfficeTextShapingRequest(
                sequence,
                ManagedTextShapingTestAssets.FamilyName,
                fontData,
                isOpenTypeCff: false,
                unitsPerEm: 1000));

        Assert.True(OfficeManagedTextShaper.RequiresComplexLayout(sequence));
        Assert.True(fallback.Incomplete);
        Assert.Null(managedResult);
    }

    [Fact]
    public void RasterCanvas_ReportsOneManagedFallbackApproximation() {
        // The managed shaper declines a required ligature that the font has no rule for.
        var diagnostics = new List<OfficeDiagnostic>();
        var fonts = new OfficeFontFaceCollection().Add(
            ManagedTextShapingTestAssets.FamilyName,
            ManagedTextShapingTestAssets.CreateFont(
                0x0627,
                0x0644,
                0xFEFB));
        var canvas = new OfficeRasterCanvas(
            new OfficeRasterImage(120, 40, OfficeColor.White),
            font: null,
            fonts: fonts,
            diagnosticSink: diagnostics,
            diagnosticSource: "managed Arabic test");

        canvas.MeasureText("لا", 18D, ManagedTextShapingTestAssets.FamilyName);
        canvas.DrawTextLine(
            "لا",
            0D,
            0D,
            18D,
            OfficeColor.Black,
            fontFamily: ManagedTextShapingTestAssets.FamilyName);

        OfficeDiagnostic diagnostic = Assert.Single(diagnostics);
        Assert.Equal(OfficeImageExportDiagnosticCodes.TextShapingFallback, diagnostic.Code);
        Assert.Equal(OfficeConversionLossKind.Approximation, diagnostic.LossKind);
        Assert.Equal("managed Arabic test", diagnostic.Location);
    }

    [Fact]
    public void RasterCanvas_ReportsIncompleteFallbackForUnsupportedJoiningScript() {
        var diagnostics = new List<OfficeDiagnostic>();
        var fonts = new OfficeFontFaceCollection().Add(
            ManagedTextShapingTestAssets.FamilyName,
            ManagedTextShapingTestAssets.CreateFont(0x0710, 0x0720, 0x072B));
        var canvas = new OfficeRasterCanvas(
            new OfficeRasterImage(120, 40, OfficeColor.White),
            font: null,
            fonts: fonts,
            diagnosticSink: diagnostics);

        canvas.MeasureText("ܫܠܐ", 18D, ManagedTextShapingTestAssets.FamilyName);

        OfficeDiagnostic diagnostic = Assert.Single(diagnostics);
        Assert.Equal(OfficeImageExportDiagnosticCodes.TextShapingFallback, diagnostic.Code);
        Assert.Contains("cannot provide complete", diagnostic.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void RasterCanvas_HostProviderSuppressesManagedFallbackDiagnostic() {
        var diagnostics = new List<OfficeDiagnostic>();
        var fonts = new OfficeFontFaceCollection().Add(
            ManagedTextShapingTestAssets.FamilyName,
            ManagedTextShapingTestAssets.CreateFont(0x0627, 0x0628));
        var provider = new ManagedTextShapingTestAssets.RecordingProvider();
        var canvas = new OfficeRasterCanvas(
            new OfficeRasterImage(120, 40, OfficeColor.White),
            font: null,
            fonts: fonts,
            textShapingProvider: provider,
            diagnosticSink: diagnostics);

        canvas.MeasureText("اب", 18D, ManagedTextShapingTestAssets.FamilyName);

        Assert.Empty(diagnostics);
        Assert.Equal("اب", Assert.Single(provider.Requests).Text);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void RasterCanvas_TurnsLettersOfRunsWithoutUsableVerticalPositioning(bool topToBottom) {
        byte[] fontData = ManagedTextShapingTestAssets.CreateFont('A');
        var fonts = new OfficeFontFaceCollection().Add("Vertical Contract", fontData);
        var glyph = new OfficeShapedGlyph(1, "A", 0, advanceWidth: 600);
        var result = topToBottom
            ? new OfficeTextShapingResult(new[] { glyph }, OfficeTextDirection.TopToBottom)
            : new OfficeTextShapingResult(new[] { glyph });
        var diagnostics = new List<OfficeDiagnostic>();
        var options = new OfficeDrawingRasterRenderOptions {
            Background = OfficeColor.White, DiagnosticSink = diagnostics, TextShapingProvider = new RasterMappingTextShapingProvider(result)
        };
        OfficeRasterImage Render(OfficeDrawing drawing) {
            drawing.Fonts.AddRange(fonts);
            return OfficeDrawingRasterRenderer.Render(drawing, options);
        }
        var font = new OfficeFontInfo("Vertical Contract", 24D);

        OfficeRasterImage turned = Render(new OfficeDrawing(80D, 80D).AddVerticalText("A", 10D, 10D, 40D, 60D, font, OfficeColor.Black));

        // The ink of a letter on its side is as high as the letter is wide.
        (int width, int height) = InkSize(Render(new OfficeDrawing(80D, 80D).AddText("A", 10D, 10D, 60D, 40D, font, OfficeColor.Black)));
        (int turnedWidth, int turnedHeight) = InkSize(turned);
        Assert.InRange(turnedWidth - height, -1, 1);
        Assert.InRange(turnedHeight - width, -1, 1);
        Assert.NotEqual(width, height);
        Assert.Empty(diagnostics);
    }

    private static (int Width, int Height) InkSize(OfficeRasterImage image) {
        var ink = Enumerable.Range(0, image.Height).SelectMany(y => Enumerable.Range(0, image.Width).Select(x => (X: x, Y: y)))
            .Where(p => image.GetPixel(p.X, p.Y).R < 128).ToArray();
        return (ink.Max(p => p.X) - ink.Min(p => p.X) + 1, ink.Max(p => p.Y) - ink.Min(p => p.Y) + 1);
    }

    private sealed class RasterMappingTextShapingProvider : IOfficeTextShapingProvider {
        private readonly OfficeTextShapingResult _result;

        internal RasterMappingTextShapingProvider(params OfficeShapedGlyph[] glyphs) {
            _result = new OfficeTextShapingResult(glyphs);
        }

        internal RasterMappingTextShapingProvider(OfficeTextShapingResult result) {
            _result = result;
        }

        internal List<OfficeTextShapingRequest> Requests { get; } = new();

        public OfficeTextShapingResult? ShapeText(OfficeTextShapingRequest request) {
            Requests.Add(request);
            return _result.Direction == OfficeTextDirection.TopToBottom && request.Direction != OfficeTextDirection.TopToBottom ? null : _result;
        }
    }
}
