using System.Xml.Linq;
using System.Text;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfOutputIntentCompositionTests {
    private static string Fixture(string name) => Path.Combine(AppContext.BaseDirectory,
        "Pdf", "Fixtures", "Rendering", "OutputIntent", name);

    [Theory]
    [InlineData(2, "Opacity proof")]
    [InlineData(3, "Multiply proof")]
    [InlineData(4, "Image mask proof")]
    public void ProducerPages_ProofCompositedPixelsAndKeepTextGeometry(int pageNumber, string label) {
        byte[] pdf = File.ReadAllBytes(Fixture("reportlab-output-intent.pdf"));
        PdfReadPage page = PdfReadDocument.Open(pdf).Pages[pageNumber - 1];
        var before = page.GetTextSpans().Select(span => (span.Text, span.X, span.Y, span.Advance)).ToArray();
        Assert.Equal(label, string.Concat(before.Select(span => span.Text)));
        Assert.Equal(6D, before[0].X, 4);
        Assert.Equal(82D, before[0].Y, 4);

        OfficeDrawing drawing = page.ToDrawing();
        OfficeDrawingText[] drawingText = DrawingText(drawing).ToArray();
        Assert.Equal(label, string.Concat(drawingText.Select(text => text.Text)));
        Assert.Equal(6D, drawingText[0].X, 4);
        Assert.Equal(4D, drawingText[0].Y, 4);
        Assert.True(OfficePngReader.TryDecode(File.ReadAllBytes(Fixture($"page-{pageNumber}-reference.png")), out OfficeRasterImage? reference));
        Assert.NotNull(reference);
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(drawing, background: OfficeColor.White);
        Assert.Equal(128, raster.Width);
        Assert.Equal(96, raster.Height);
        foreach (int x in new[] { 20, 56, 99 }) AssertColor(reference!.GetPixel(x, 56), raster.GetPixel(x, 56));

        PdfRenderCapabilityDiagnostic diagnostic = Assert.Single(page.GetRenderCapabilityDiagnostics(),
            item => item.Code == "render.colorspace.icc-output-intent-post-composition");
        Assert.Equal(PdfRenderSupportLevel.Supported, diagnostic.SupportLevel);
        Assert.Equal(OfficeConversionLossKind.None, diagnostic.LossKind);
        Assert.DoesNotContain(page.GetRenderCapabilityDiagnostics(), item => item.Code == "render.colorspace.icc-output-intent-transparency-simplified");
        Assert.Equal(before, page.GetTextSpans().Select(span => (span.Text, span.X, span.Y, span.Advance)).ToArray());
        Assert.Equal(raster.GetPixels(), OfficeDrawingRasterRenderer.Render(drawing.Clone(), background: OfficeColor.White).GetPixels());

        PdfPageRenderResult svgResult = Assert.Single(PdfDocument.Load(Fixture("reportlab-output-intent.pdf"))
            .Render.Pages(new PdfImageExportOptions { PageSelector = OfficePageSelector.Parse(pageNumber.ToString(System.Globalization.CultureInfo.InvariantCulture)),
                Format = OfficeImageExportFormat.Svg, Scale = 1.5D
            }));
        Assert.True(svgResult.Succeeded, string.Join(" ", svgResult.Diagnostics));
        string svg = Encoding.UTF8.GetString(svgResult.Bytes!);
        XElement image = Assert.Single(XDocument.Parse(svg).Descendants(), item => item.Name.LocalName == "image");
        byte[] png = Convert.FromBase64String(image.Attribute("href")!.Value.Split(',')[1]);
        Assert.True(OfficePngReader.TryDecode(png, out OfficeRasterImage? svgRaster));
        Assert.Equal(256, svgRaster!.Width);
        Assert.Equal(192, svgRaster.Height);
        foreach (int x in new[] { 20, 56, 99 }) AssertColor(reference!.GetPixel(x, 56), svgRaster.GetPixel(x * 2, 112));
    }

    [Fact]
    public void ProducerBatch_ReportsOnlyPagesThatRequirePostComposition() {
        byte[] pdf = File.ReadAllBytes(Fixture("reportlab-output-intent.pdf"));
        IReadOnlyList<PdfPageRenderResult> results = PdfPageImageRenderer.RenderPages(pdf);
        Assert.Equal(5, results.Count);
        Assert.All(results, result => Assert.True(result.Succeeded, string.Join(" ", result.Diagnostics)));
        Assert.DoesNotContain(results[0].CapabilityDiagnostics, item => item.Code.Contains("post-composition"));
        Assert.All(results.Skip(1), result => Assert.Contains(result.CapabilityDiagnostics,
            item => item.Code == "render.colorspace.icc-output-intent-post-composition"));
    }

    [Fact]
    public void SupportedProof_ReportsVisualDifferencesWithoutIncompletePages() {
        PdfVisualComparisonReport report = PdfVisualComparer.Compare(
            File.ReadAllBytes(Fixture("reportlab-authored.pdf")),
            File.ReadAllBytes(Fixture("reportlab-output-intent.pdf")));
        Assert.Equal(0, report.IncompletePageCount);
        Assert.True(report.DifferentPageCount > 0);
        Assert.Contains(report.Pages[1].ActualCapabilityDiagnostics,
            item => item.Code == "render.colorspace.icc-output-intent-post-composition");
    }

    [Fact]
    public void NestedProofedSvg_UsesFontsRegisteredOnlyOnTheAncestor() {
        OfficeDrawing page = PdfReadDocument.Open(File.ReadAllBytes(Fixture("reportlab-output-intent.pdf"))).Pages[1].ToDrawing();
        page.AddText("Opacity proof", 6, 68, 116, 22, new OfficeFontInfo("Ancestor Font", 14));
        var parent = new OfficeDrawing(128, 96).AddDrawing(page, 0, 0);
        OfficeRasterImage withoutAncestor = OfficeDrawingRasterRenderer.Render(parent);
        parent.Fonts.Add("Ancestor Font", page.Fonts.Faces[0].Data);
        OfficeRasterImage expected = OfficeDrawingRasterRenderer.Render(parent);
        Assert.False(withoutAncestor.GetPixels().SequenceEqual(expected.GetPixels()));

        XElement image = Assert.Single(XDocument.Parse(OfficeDrawingSvgExporter.ToSvg(parent)).Descendants(),
            item => item.Name.LocalName == "image");
        Assert.True(OfficePngReader.TryDecode(Convert.FromBase64String(image.Attribute("href")!.Value.Split(',')[1]),
            out OfficeRasterImage? actual));
        Assert.Equal(expected.GetPixels(), actual!.GetPixels());
    }

    [Fact]
    public void SvgExport_PreservesRequestedTransparentBackdrop() {
        PdfReadPage page = PdfReadDocument.Open(File.ReadAllBytes(Fixture("reportlab-output-intent.pdf"))).Pages[1];
        OfficeImageExportResult result = page.ToImage(new PdfImageExportOptions { Format = OfficeImageExportFormat.Svg, Scale = 0.75D, BackgroundColor = OfficeColor.Transparent });
        XElement image = Assert.Single(XDocument.Parse(Encoding.UTF8.GetString(result.Bytes)).Descendants(),
            item => item.Name.LocalName == "image");
        Assert.True(OfficePngReader.TryDecode(Convert.FromBase64String(image.Attribute("href")!.Value.Split(',')[1]),
            out OfficeRasterImage? raster));
        Assert.Equal((byte)0, raster!.GetPixel(0, 0).A);
        Assert.InRange(raster.GetPixel(99, 56).A, (byte)127, (byte)129);
    }

    [Fact]
    public void SvgExport_RejectsProofSurfaceBeyondTheCallerRasterBudget() {
        PdfReadPage page = PdfReadDocument.Open(File.ReadAllBytes(Fixture("reportlab-output-intent.pdf"))).Pages[1];
        OfficeImageExportLimitException error = Assert.Throws<OfficeImageExportLimitException>(() =>
            page.ToImage(new PdfImageExportOptions { Format = OfficeImageExportFormat.Svg, Scale = 0.75D, MaxRasterPixels = 100, RasterOverflowBehavior = OfficeRasterOverflowBehavior.Throw }));
        Assert.Equal(100, error.MaximumPixels);
        Assert.Equal(128 * 96, error.RequestedPixels);
    }

    [Fact]
    public void ProofedSvg_ReportsTheCallerEncodedByteBudget() {
        OfficeDrawing drawing = PdfReadDocument.Open(File.ReadAllBytes(Fixture("reportlab-output-intent.pdf"))).Pages[1].ToDrawing();
        OfficeImageExportBatchLimitException error = Assert.Throws<OfficeImageExportBatchLimitException>(() =>
            drawing.ToImage(new OfficeImageExportOptions { Format = OfficeImageExportFormat.Svg, MaxOutputBytes = 256 }));
        Assert.Equal(nameof(OfficeImageExportOptions.MaxOutputBytes), error.LimitName);
        Assert.Equal(256, error.Maximum);
        Assert.True(error.Actual > error.Maximum);
    }

    [Fact]
    public void ProofedSvg_RejectsImageOmissionEvenWithASmallPage() {
        OfficeDrawing drawing = PdfReadDocument.Open(File.ReadAllBytes(Fixture("reportlab-output-intent.pdf"))).Pages[1].ToDrawing();
        drawing.AddImage(OfficePngWriter.Encode(new OfficeRasterImage(200, 200, OfficeColor.Red)), "image/png",
            new OfficeImageProjection(new OfficeImagePlacement(0, 0, 10, 10)));
        Assert.Throws<NotSupportedException>(() => drawing.ToImage(
            new OfficeImageExportOptions { Format = OfficeImageExportFormat.Svg, MaxRasterPixels = 20_000, LossPolicy = OfficeLossPolicy.Fail }));
    }

    [Fact]
    public void PortableDrawing_RejectsDestinationProofInsteadOfLosingItsAppearance() {
        OfficeDrawing drawing = PdfReadDocument.Open(File.ReadAllBytes(Fixture("reportlab-output-intent.pdf"))).Pages[4].ToDrawing();
        var options = new OfficeDrawingPortableOptions("Carlito");
        Assert.True(OfficeDrawingPortableExporter.TryExportJson(drawing.CreateCompositionSource(), options,
            out _, out IReadOnlyList<OfficeDiagnostic> controlDiagnostics), string.Join(" ", controlDiagnostics.Select(item => item.Message)));
        Assert.False(OfficeDrawingPortableExporter.TryExportJson(drawing, options, out string? json,
            out IReadOnlyList<OfficeDiagnostic> diagnostics));
        Assert.Null(json);
        Assert.Equal("DRAWING_COLOR_TRANSFORM_UNSUPPORTED", Assert.Single(diagnostics).Code);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void EnlargedSvg_RetainsAccumulatedProofSurfaceDensity(bool pattern) {
        OfficeDrawing page = PdfReadDocument.Open(File.ReadAllBytes(Fixture("reportlab-output-intent.pdf"))).Pages[1].ToDrawing();
        var drawing = new OfficeDrawing(512, 384);
        if (pattern) drawing.AddTilingPattern(page, new OfficeImagePlacement(0, 0, 512, 384), 128, 96,
            transform: OfficeTransform.Scale(4, 4));
        else drawing.AddEffectDrawing(new OfficeDrawing(256, 192).AddEffectDrawing(page, OfficeTransform.Scale(2, 2)),
            OfficeTransform.Scale(2, 2));
        XElement image = Assert.Single(XDocument.Parse(OfficeDrawingSvgExporter.ToSvg(drawing)).Descendants(),
            item => item.Name.LocalName == "image");
        Assert.True(OfficePngReader.TryDecode(Convert.FromBase64String(image.Attribute("href")!.Value.Split(',')[1]),
            out OfficeRasterImage? raster));
        Assert.Equal(512, raster!.Width);
        Assert.Equal(384, raster.Height);
    }

    [Fact]
    public void CancellingSvgScales_UseTheIdentityProofSurfaceWithinTheRasterBudget() {
        OfficeDrawing page = PdfReadDocument.Open(File.ReadAllBytes(Fixture("reportlab-output-intent.pdf"))).Pages[1].ToDrawing();
        var inner = new OfficeDrawing(128, 96).AddEffectDrawing(page, OfficeTransform.Scale(0.01D, 1D));
        var nested = new OfficeDrawing(128, 96).AddEffectDrawing(inner, OfficeTransform.Scale(100D, 1D));
        var options = new OfficeImageExportOptions { Format = OfficeImageExportFormat.Svg, MaxRasterPixels = 20_000 };

        OfficeRasterImage identity = EmbeddedRaster(new OfficeDrawing(128, 96).AddEffectDrawing(page, OfficeTransform.Identity));
        OfficeRasterImage actual = EmbeddedRaster(nested);
        Assert.Equal(128, actual.Width);
        Assert.Equal(96, actual.Height);
        Assert.Equal(identity.GetPixels(), actual.GetPixels());

        OfficeRasterImage EmbeddedRaster(OfficeDrawing drawing) {
            OfficeImageExportResult result = drawing.ToImage(options);
            XElement image = Assert.Single(XDocument.Parse(Encoding.UTF8.GetString(result.Bytes)).Descendants(),
                element => element.Name.LocalName == "image");
            Assert.True(OfficePngReader.TryDecode(Convert.FromBase64String(image.Attribute("href")!.Value.Split(',')[1]),
                out OfficeRasterImage? raster));
            return raster!;
        }
    }

    [Theory]
    [InlineData(1D)]
    [InlineData(1.7D)]
    public void ProducerTiles_MatchWholeProofWithoutAllocatingTheWholePage(double scale) {
        byte[] pdf = File.ReadAllBytes(Fixture("reportlab-output-intent.pdf"));
        OfficeDrawing drawing = PdfReadDocument.Open(pdf).Pages[3].ToDrawing();
        OfficeRasterImage whole = OfficeDrawingRasterRenderer.Render(drawing, scale, OfficeColor.White);
        var renderer = new PdfPageDisplayRenderer(PdfDocument.Load(pdf), 1, 1_000_000);
        var limits = new PdfPageRegionLimits { MaximumRegionPixels = 16, MaximumWorkingPixels = 1024 };
        OfficeRasterImage tile = renderer.RenderRegion(4, scale, 54, 54, 4, 4, limits, default);
        for (int y = 0; y < 4; y++)
            for (int x = 0; x < 4; x++) Assert.Equal(whole.GetPixel(54 + x, 54 + y), tile.GetPixel(x, y));
    }

    [Theory]
    [InlineData(1D, 0D, 5D, 7D)]
    [InlineData(1D, 0D, 5.25D, 7.5D)]
    [InlineData(1.7D, 0D, 5.25D, 7.5D)]
    [InlineData(1D, 30D, 70D, 7D)]
    public void NestedProofTiles_KeepTheSourceGridWithinTheWorkingBudget(double density, double rotation, double x, double y) {
        OfficeDrawing page = PdfReadDocument.Open(File.ReadAllBytes(Fixture("reportlab-output-intent.pdf"))).Pages[4].ToDrawing();
        var parent = new OfficeDrawing(256, 256);
        if (density == 1D && rotation == 0D) parent.AddDrawing(page, x, y);
        else parent.AddEffectDrawing(page,
            OfficeTransform.Scale(density, density).Then(OfficeTransform.RotateDegrees(rotation)).Then(OfficeTransform.Translate(x, y)));
        OfficeRasterImage whole = OfficeDrawingRasterRenderer.Render(parent);
        OfficePoint sample = OfficeTransform.Scale(density, density).Then(OfficeTransform.RotateDegrees(rotation))
            .Then(OfficeTransform.Translate(x, y)).TransformPoint(new OfficePoint(40, 56));
        int left = (int)sample.X - 2, top = (int)sample.Y - 2;
        OfficeRasterImage tile = OfficeDrawingRasterRenderer.RenderRegion(parent,
            new OfficeDrawingRasterRenderOptions { MaximumRasterPixels = 1024 }, left, top, 4, 4);
        for (int row = 0; row < 4; row++)
            for (int column = 0; column < 4; column++)
                Assert.Equal(whole.GetPixel(left + column, top + row), tile.GetPixel(column, row));
    }

    [Theory]
    [InlineData(90D, false)]
    [InlineData(0D, true)]
    public void ProofTiles_TranslateDescendantClipAndFrameCenterTogether(double rotation, bool mirror) {
        OfficeDrawing page = PdfReadDocument.Open(File.ReadAllBytes(Fixture("reportlab-output-intent.pdf"))).Pages[4].ToDrawing();
        OfficeShape shape = OfficeShape.Rectangle(20, 20);
        shape.FillColor = OfficeColor.FromRgb(0, 255, 0);
        shape.StrokeWidth = 0;
        var child = new OfficeDrawing(20, 20).AddShape(shape, 0, 0);
        page.AddClippedDrawing(child, 40, 40, OfficeClipPath.Rectangle(20, 20),
            new OfficeImageFrameTransform(rotation, 50, 50, flipHorizontal: mirror));
        var parent = new OfficeDrawing(128, 96).AddDrawing(page, 0, 0);
        OfficeRasterImage whole = OfficeDrawingRasterRenderer.Render(parent);
        Assert.True(whole.GetPixel(42, 42).G > whole.GetPixel(42, 42).R);
        OfficeRasterImage tile = OfficeDrawingRasterRenderer.RenderRegion(parent,
            new OfficeDrawingRasterRenderOptions { MaximumRasterPixels = 1024 }, 42, 42, 4, 4);
        for (int y = 0; y < 4; y++)
            for (int x = 0; x < 4; x++) Assert.Equal(whole.GetPixel(42 + x, 42 + y), tile.GetPixel(x, y));
    }

    [Theory]
    [InlineData("drawing")]
    [InlineData("clip")]
    [InlineData("effect")]
    [InlineData("pattern")]
    public void NestedProducerPage_KeepsItsOwnProofedSurface(string composition) {
        byte[] pdf = File.ReadAllBytes(Fixture("reportlab-output-intent.pdf"));
        OfficeDrawing page = PdfReadDocument.Open(pdf).Pages[1].ToDrawing();
        var drawing = new OfficeDrawing(150, 120);
        switch (composition) {
            case "drawing": drawing.AddDrawing(page, 5, 7); break;
            case "clip": drawing.AddClippedDrawing(page, 5, 7, OfficeClipPath.Rectangle(128, 96)); break;
            case "effect": drawing.AddEffectDrawing(page, OfficeTransform.Translate(5, 7)); break;
            case "pattern":
                drawing.AddTilingPattern(page, new OfficeImagePlacement(5, 7, 128, 96), 128, 96, originX: 5, originY: 7);
                break;
        }
        OfficeRasterImage expected = OfficeDrawingRasterRenderer.Render(page);
        OfficeRasterImage actual = OfficeDrawingRasterRenderer.Render(drawing);
        foreach (int x in new[] { 20, 56, 99 }) Assert.Equal(expected.GetPixel(x, 56), actual.GetPixel(x + 5, 63));
        Assert.Equal(expected.GetPixel(5, 70).A, actual.GetPixel(10, 77).A);
        Assert.Equal((byte)0, actual.GetPixel(0, 0).A);
        XElement image = Assert.Single(XDocument.Parse(OfficeDrawingSvgExporter.ToSvg(drawing)).Descendants(),
            item => item.Name.LocalName == "image");
        Assert.True(OfficePngReader.TryDecode(Convert.FromBase64String(image.Attribute("href")!.Value.Split(',')[1]),
            out OfficeRasterImage? svgRaster));
        Assert.Equal(expected.GetPixels(), svgRaster!.GetPixels());
    }

    private static void AssertColor(OfficeColor expected, OfficeColor actual) {
        Assert.InRange(Math.Abs(actual.R - expected.R), 0, 4);
        Assert.InRange(Math.Abs(actual.G - expected.G), 0, 4);
        Assert.InRange(Math.Abs(actual.B - expected.B), 0, 4);
        Assert.Equal((byte)255, actual.A);
    }

    private static IEnumerable<OfficeDrawingText> DrawingText(OfficeDrawing drawing) {
        foreach (OfficeDrawingElement element in drawing.Elements) {
            if (element is OfficeDrawingText text) yield return text;
            else if (element is OfficeDrawingGroup group)
                foreach (OfficeDrawingText child in DrawingText(group.InnerDrawing)) yield return child;
            else if (element is OfficeDrawingEffectGroup effect)
                foreach (OfficeDrawingText child in DrawingText(effect.InnerDrawing)) yield return child;
        }
    }
}
