using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.Visio.Pdf;
using Xunit;

namespace OfficeIMO.Visio.Tests;

public sealed class VisioDrawingProjectionTests {
    [Theory]
    [InlineData(VisioPackageType.Drawing)]
    [InlineData(VisioPackageType.Template)]
    public void PhysicalPageSizesBlankPagesAndCachedScaleSurviveBothSerializationFamilies(VisioPackageType family) {
        VisioDocument source = VisioDocument.Create(new VisioCreateOptions { PackageType = family });
        VisioPage first = source.AddPage("Scaled", OfficeLength.Inches(12), OfficeLength.Inches(8));
        first.PageScale = new VisioScaleSetting(0.25, VisioMeasurementUnit.Inches);
        first.DrawingScale = new VisioScaleSetting(1, VisioMeasurementUnit.Inches);
        VisioShape shape = first.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(6, first.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(4, first.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(4, first.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, first.DefaultUnit)), "Searchable label");
        shape.TextStyle = new VisioTextStyle { FontFamily = "Arial", FontSize = OfficeLength.Points(10) };
        source.AddPage("Tiny", OfficeLength.Inches(0.001), OfficeLength.Inches(0.002));
        source.AddPage("Blank", OfficeLength.Inches(2), OfficeLength.Inches(3));
        foreach (VisioDocument candidate in Reopened(source)) {
            byte[] before = candidate.ToVdx().Value;
            var projected = candidate.ToDrawingsResult();
            Assert.Equal(3, projected.Value.Count);
            Assert.Equal((216D, 144D), (projected.Value[0].Width, projected.Value[0].Height));
            Assert.Equal(OfficeLength.Inches(0.001).ToPoints(), projected.Value[1].Width, 9);
            Assert.Equal(OfficeLength.Inches(0.002).ToPoints(), projected.Value[1].Height, 9);
            Assert.Empty(projected.Value[1].Elements);
            OfficeConversionReport conversionReport = null!;
            PdfDocument conversion = candidate.ToPdf(DiagramOptions(r => conversionReport = r));
            PdfDocument pdf = PdfDocument.Load(new System.IO.MemoryStream(conversion.ToBytes()));
            Assert.Equal(3, pdf.Pages.Count);
            Assert.Equal(new OfficePageSize(OfficeLength.Points(216D), OfficeLength.Points(144D)), pdf.Pages[0].GetPageSize());
            Assert.Equal(new OfficePageSize(OfficeLength.Points(144D), OfficeLength.Points(216D)), pdf.Pages[2].GetPageSize());
            Assert.Contains("Searchable label", NormalizeText(pdf.ExtractText()));
            Assert.DoesNotContain(conversionReport.Diagnostics, warning => warning.Code == "pdf-projection-visio-semantic-fallback");
            Assert.Equal(before, candidate.ToVdx().Value);
        }
    }

    [Fact]
    public void ScreenAndPrintSelectionKeepsChildrenAndConnectorsIndependentOfTheirParentAndEndpoints() {
        VisioDocument document = VisioDocument.Create();
        VisioPage page = document.AddPage("Layers", OfficeLength.Inches(5), OfficeLength.Inches(4));
        VisioLayer hidden = page.AddLayer("Hidden"); hidden.Visible = false; hidden.Print = false;
        VisioLayer print = page.AddLayer("Print"); print.Visible = false; print.Print = true;
        var group = new VisioShape("group") { Type = "Group", PinX = OfficeLength.Inches(0), PinY = OfficeLength.Inches(0), LocPinX = OfficeLength.Inches(0), LocPinY = OfficeLength.Inches(0 )};
        group.LayerNames.Add(hidden.Name);
        var child = new VisioShape("child", OfficeLength.Inches(1), OfficeLength.Inches(1), OfficeLength.Inches(1), OfficeLength.Inches(1), "Visible child");
        group.ChildList.Add(child); page.ShapeList.Add(group);
        VisioShape printOnly = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(3, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, page.DefaultUnit)), "Print only"); printOnly.LayerNames.Add(print.Name);
        VisioConnector connector = page.AddConnector("route", child, printOnly, ConnectorKind.Straight);
        connector.Label = "Independent route";
        string PrintText(VisioLayerRenderMode mode) => PdfDocument.Load(new System.IO.MemoryStream(document.ToPdf(new VisioPdfExportOptions {
            Mode = VisioPdfProjectionMode.DiagramPages, DrawingOptions = new VisioDrawingOptions { LayerMode = mode }
        }).ToBytes())).ExtractText();
        Assert.Contains("Visible child", PrintText(VisioLayerRenderMode.Visible));
        Assert.DoesNotContain("Print only", PrintText(VisioLayerRenderMode.Visible));
        Assert.Contains("Independent route", PrintText(VisioLayerRenderMode.Visible));
        Assert.Contains("Print only", PrintText(VisioLayerRenderMode.Printable));
    }

    [Fact]
    public void ObjectAndPointBudgetsAreOperationWideAndIncludeExcludedObjects() {
        VisioDocument document = VisioDocument.Create();
        VisioPage first = document.AddPage("First");
        VisioLayer hidden = first.AddLayer("Hidden"); hidden.Print = false;
        first.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, first.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, first.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, first.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, first.DefaultUnit)), "Hidden").LayerNames.Add(hidden.Name);
        document.AddPage("Second").AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, VisioMeasurementUnit.Inches)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, VisioMeasurementUnit.Inches)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, VisioMeasurementUnit.Inches)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, VisioMeasurementUnit.Inches)), "Second");
        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => document.ToDrawingsResult(new VisioDrawingOptions { MaxPages = 1 }));
        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => document.ToDrawingsResult(new VisioDrawingOptions { MaxShapes = 1 }));
        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => document.ToDrawingsResult(new VisioDrawingOptions { MaxGeometryPoints = 1 }));
        using var cancellation = new CancellationTokenSource(); cancellation.Cancel();
        Assert.Throws<OperationCanceledException>(() => document.ToDrawings(cancellationToken: cancellation.Token));
    }

    [Fact]
    public void StencilProjectionRequiresExplicitInstantiationAndUndefinedModesAreRejected() {
        VisioDocument stencil = VisioDocument.Create(new VisioCreateOptions { PackageType = VisioPackageType.Stencil });
        stencil.RegisterMaster("Box", new VisioShape("master", OfficeLength.Inches(1), OfficeLength.Inches(1), OfficeLength.Inches(1), OfficeLength.Inches(1), "Reusable"));
        Assert.Throws<InvalidOperationException>(() => stencil.ToDrawingsResult());
        Assert.Throws<InvalidOperationException>(() => stencil.ToPdf(DiagramOptions()).ToBytes());
        VisioDocument drawing = VisioDocument.Create(); drawing.AddPage("Page");
        Assert.Throws<ArgumentOutOfRangeException>(() => drawing.ToPdf(new VisioPdfExportOptions { Mode = (VisioPdfProjectionMode)100 }));
    }

    [Fact]
    public void LocatedSourceLossSurvivesPdfResultsAndStrictSavingLeavesDestinationsUntouched() {
        VisioDocument document = VisioDocument.Create();
        document.AddPage("Page").AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, VisioMeasurementUnit.Inches)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, VisioMeasurementUnit.Inches)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, VisioMeasurementUnit.Inches)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, VisioMeasurementUnit.Inches)), "Label").SetShapeData("Owner", "Operations");
        var options = new VisioPdfExportOptions { Mode = VisioPdfProjectionMode.DiagramPages, SourceName = "source.vdx" };
        OfficeConversionReport resultReport = null!;
        options.OnReport = r => resultReport = r;
        using (document.ToPdf(options)) {
            Assert.Contains(resultReport.Diagnostics, diagnostic => diagnostic.Code == "VISIO_DRAWING_METADATA" && diagnostic.LossKind == OfficeConversionLossKind.Omission && diagnostic.Location!.StartsWith("page:1:Page:shape:"));
        }
        byte[] sentinel = { 1, 2, 3 }; using var destination = new MemoryStream(); destination.Write(sentinel, 0, sentinel.Length);
        options.LossPolicy = OfficeLossPolicy.Fail;
        var failure = Assert.Throws<OfficeConversionException>(() => document.SaveAsPdf(destination, options));
        Assert.Contains(failure.Report.Diagnostics, diagnostic => diagnostic.Code == "VISIO_DRAWING_METADATA");
        Assert.Equal(sentinel, destination.ToArray());
        Assert.Throws<ArgumentException>(() => document.ToPdf(new VisioPdfExportOptions {
            DrawingOptions = new VisioDrawingOptions { LossPolicy = OfficeLossPolicy.Fail }
        }));
    }

    [Theory]
    [InlineData("clickhouse-distributed-insert.vdx", "INSERT INTO")]
    [InlineData("nxbre-chocolatebox.vdx", "binder")]
    public void IndependentProducerRunsProjectToSearchablePageContentWithoutChangingNativeXml(string name, string text) {
        var document = VisioLegacyRoutes.LoadXml(Path.Combine(AppContext.BaseDirectory, "Fixtures", "LegacyXml", name)).Value;
        foreach (VisioDocument candidate in Reopened(document)) {
            byte[] before = candidate.ToVdx().Value;
            VisioPdfExportOptions options = DiagramOptions();
            options.DrawingOptions = new VisioDrawingOptions();
            byte[] font = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "TestAssets", "SourceSansPro-Regular.otf"));
            foreach (string family in new[] { "Yandex Sans Text", "Monaco", "Arial" }) options.DrawingOptions.Fonts.Add(family, font);
            OfficeConversionReport conversionReport = null!;
            options.OnReport = r => conversionReport = r;
            PdfDocument conversion = candidate.ToPdf(options);
            PdfDocument pdf = PdfDocument.Load(new System.IO.MemoryStream(conversion.ToBytes()));
            Assert.Equal(candidate.Pages.Count, pdf.Pages.Count);
            Assert.Contains(text, NormalizeText(pdf.ExtractText()), StringComparison.OrdinalIgnoreCase);
            Assert.Contains(conversionReport.Diagnostics, diagnostic => diagnostic.Code == "VISIO_DRAWING_TEXT_LAYOUT");
            Assert.Equal(before, candidate.ToVdx().Value);
        }
    }

    [Fact]
    public void AngularBitmapStaysAnImageInDiagramPdfAndRetainsDecodeDiagnostics() {
        var document = VisioLegacyRoutes.LoadXml(Path.Combine(AppContext.BaseDirectory, "Fixtures", "LegacyXml", "angularjs-simple-scope.vdx")).Value;
        byte[] before = document.ToVdx().Value;
        OfficeConversionReport conversionReport = null!;
        var conversion = document.ToPdf(DiagramOptions(r => conversionReport = r));
        PdfExtractedImage image = Assert.Single(PdfDocument.Load(new System.IO.MemoryStream(conversion.ToBytes())).Pages.SelectMany(page => page.GetImages()));
        Assert.True(OfficeRasterImageDecoder.TryDecode(image.Bytes, out OfficeRasterImage? raster));
        Assert.Equal((113, 155), (raster!.Width, raster.Height));
        Assert.Contains(conversionReport.Diagnostics, diagnostic => diagnostic.Code == "VISIO_BITMAP_SIZE_NORMALIZED" && diagnostic.LossKind == OfficeConversionLossKind.None);
        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => document.ToDrawingsResult(new VisioDrawingOptions { MaxTotalImageBytes = 1 }));
        Assert.Equal(before, document.ToVdx().Value);
        VisioDocument repeated = VisioLegacyRoutes.LoadXml(new MemoryStream(before)).Value;
        repeated.DuplicatePage(repeated.Pages[0], new VisioPageDuplicationOptions { Name = "Repeated image" });
        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => repeated.ToDrawingsResult(new VisioDrawingOptions { MaxTotalImagePixels = 113 * 155 }));
    }

    [Fact]
    public void ADiagramWithMoreSoftShadowsThanItsImageLimitStillBecomesAPdf() {
        VisioDocument document = VisioDocument.Create();
        VisioPage page = document.AddPage("Shadows", OfficeLength.Inches(8), OfficeLength.Inches(4));
        AddShapeWithShadow(page, 1D);
        OfficeRasterImage shadow = DecodeImage(Assert.Single(Images(page.ToDrawing())).Bytes);
        for (int index = 2; index <= 5; index++) AddShapeWithShadow(page, index);

        // The limit has room for two of the five shadows.
        OfficeConversionReport report = null!;
        VisioPdfExportOptions options = DiagramOptions(value => report = value);
        options.DrawingOptions.MaxTotalImagePixels = 2L * shadow.Width * shadow.Height;
        byte[] pdf = document.ToPdf(options).ToBytes();

        OfficeDiagnostic warning = Assert.Single(report.Diagnostics, diagnostic => diagnostic.Code == "VISIO_DRAWING_SHADOW_LIMIT");
        Assert.Equal((OfficeDiagnosticSeverity.Warning, OfficeConversionLossKind.Omission), (warning.Severity, warning.LossKind));
        Assert.EndsWith(": 3.", warning.Message, StringComparison.Ordinal);
        string text = PdfDocument.Load(pdf).Read().Text;
        Assert.All(Enumerable.Range(1, 5), index => Assert.Contains("Step " + index, text, StringComparison.Ordinal));
        Assert.Equal(2, Images(page.ToDrawing(new VisioDrawingOptions { MaxTotalImagePixels = 2L * shadow.Width * shadow.Height })).Count());
    }

    [Fact]
    public void NoMoreShadowPicturesAreDrawnOnceOneIsOverTheByteLimit() {
        VisioPage page = VisioDocument.Create().AddPage("Shadows", OfficeLength.Inches(8), OfficeLength.Inches(4));
        AddShapeWithShadow(page, 1D);
        int bytes = Assert.Single(Images(page.ToDrawing())).Bytes.Length;
        AddShapeWithShadow(page, 2D).Width = OfficeLength.Inches(0.1);

        OfficeConversionReport report = null!;
        OfficeDrawing drawing = page.ToDrawing(new VisioDrawingOptions { MaxTotalImageBytes = bytes - 1, OnReport = value => report = value });

        Assert.Empty(Images(drawing));
        Assert.EndsWith(": 2.", Assert.Single(report.Diagnostics, diagnostic => diagnostic.Code == "VISIO_DRAWING_SHADOW_LIMIT").Message, StringComparison.Ordinal);
    }

    [Fact]
    public void ShadowsMakeRoomForAPictureThatComesAfterThem() {
        VisioDocument document = VisioLegacyRoutes.LoadXml(Path.Combine(AppContext.BaseDirectory, "Fixtures", "LegacyXml", "angularjs-simple-scope.vdx")).Value;
        document.DuplicatePage(document.Pages[0], new VisioPageDuplicationOptions { Name = "Second picture" });
        AddShapeWithShadow(document.Pages[0], 1D);
        // The limit has room for the picture of each page, or for one picture and the shadow.
        OfficeConversionReport report = null!;
        IReadOnlyList<OfficeDrawing> drawings = document.ToDrawings(new VisioDrawingOptions { MaxTotalImagePixels = 2 * 113 * 155, OnReport = value => report = value });

        Assert.All(drawings, drawing => Assert.Equal(113, DecodeImage(Assert.Single(Images(drawing)).Bytes).Width));
        string warning = Assert.Single(report.Diagnostics, diagnostic => diagnostic.Code == "VISIO_DRAWING_SHADOW_LIMIT").Message;

        // Nothing of this shape is drawn, so it has no shadow to leave out.
        VisioShape empty = AddShapeWithShadow(document.Pages[0], 2D);
        empty.FillPattern = empty.LinePattern = 0;
        document.ToDrawings(new VisioDrawingOptions { MaxTotalImagePixels = 2 * 113 * 155, OnReport = value => report = value });
        Assert.Equal(warning, Assert.Single(report.Diagnostics, diagnostic => diagnostic.Code == "VISIO_DRAWING_SHADOW_LIMIT").Message);
    }

    [Fact]
    public void AShadowLeftOutForItsImageSizeLeavesItsPointsToTheNextOne() {
        VisioPage page = VisioDocument.Create().AddPage("Shadows", OfficeLength.Inches(8), OfficeLength.Inches(4));
        VisioShape soft = AddShapeWithShadow(page, 1D), sharp = AddShapeWithShadow(page, 2D);
        VisioShadow? softShadow = soft.Shadow;
        soft.Shadow = null;
        sharp.Shadow = VisioShadow.FromTheme(OfficeColor.Black, 0.05D, 45D, 0D);
        // The fewest points that hold both shapes and the sharp shadow.
        int points = Enumerable.Range(1, 1000).First(limit => {
            OfficeConversionReport? tried = null;
            try { page.ToDrawing(new VisioDrawingOptions { MaxGeometryPoints = limit, OnReport = value => tried = value }); }
            catch (OfficeLimitExceededException) { return false; }
            return tried!.Diagnostics.All(diagnostic => diagnostic.Code != "VISIO_DRAWING_SHADOW_LIMIT");
        });
        soft.Shadow = softShadow;

        OfficeConversionReport report = null!;
        page.ToDrawing(new VisioDrawingOptions { MaxGeometryPoints = points, MaxTotalImagePixels = 1, OnReport = value => report = value });

        Assert.EndsWith(": 1.", Assert.Single(report.Diagnostics, diagnostic => diagnostic.Code == "VISIO_DRAWING_SHADOW_LIMIT").Message, StringComparison.Ordinal);
    }

    private static VisioShape AddShapeWithShadow(VisioPage page, double x) {
        VisioShape shape = page.AddRectangleAtPin(OfficeLength.Inches(x), OfficeLength.Inches(2), OfficeLength.Inches(0.7), OfficeLength.Inches(0.5), "Step " + x);
        shape.Shadow = VisioShadow.FromTheme(OfficeColor.Black, 0.05D, 45D, 0.1D);
        return shape;
    }

    private static IEnumerable<OfficeDrawingImage> Images(OfficeDrawing drawing) => drawing.Elements.SelectMany(element => element switch {
        OfficeDrawingImage image => new[] { image },
        OfficeDrawingEffectGroup group => Images(group.Drawing),
        OfficeDrawingGroup group => Images(group.Drawing),
        _ => Enumerable.Empty<OfficeDrawingImage>()
    });

    private static OfficeRasterImage DecodeImage(byte[] bytes) {
        Assert.True(OfficeRasterImageDecoder.TryDecode(bytes, out OfficeRasterImage? image)); return image!;
    }

    [Fact]
    public void JustifiedParagraphsReachTheSharedParagraphLayout() {
        VisioPage page = VisioDocument.Create().AddPage("Justified");
        VisioShape shape = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(3, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, page.DefaultUnit)), "One two three\nfour five six");
        shape.TextStyle = new VisioTextStyle { HorizontalAlignment = OfficeAlignment.Justify };
        OfficeDrawing scene = page.ToDrawingResult().Value;
        OfficeDrawingEffectGroup group = Assert.Single(scene.Elements.OfType<OfficeDrawingEffectGroup>());
        OfficeDrawingRichText text = Assert.Single(group.Drawing.Elements.OfType<OfficeDrawingRichText>());
        Assert.Equal(OfficeAlignment.Justify, Assert.Single(text.Paragraphs!).Alignment);
    }

    [Fact]
    public void TextTallerThanItsFrameRemainsSearchable() {
        VisioDocument source = VisioDocument.Create(); source.UseMastersByDefault = false;
        VisioPage page = source.AddPage("Fitting");
        page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(.3, page.DefaultUnit)), "Fit me fully").TextStyle = new VisioTextStyle { FontSize = OfficeLength.Points(24) };
        page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(4, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(4, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(.001, page.DefaultUnit)), "Tiny frame").TextStyle = new VisioTextStyle {
            FontSize = OfficeLength.Points(24), TopMargin = OfficeLength.Inches(0), BottomMargin = OfficeLength.Inches(0)
        };
        // Like Visio, text taller than its block overflows it instead of disappearing.
        page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(4, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(.1, page.DefaultUnit)), "Overflows the block").TextStyle = new VisioTextStyle {
            FontSize = OfficeLength.Points(24), TopMargin = OfficeLength.Inches(0), BottomMargin = OfficeLength.Inches(0)
        };
        foreach (VisioDocument document in Reopened(source)) {
            byte[] before = document.ToVdx().Value;
            OfficeConversionReport resultReport = null!;
            var result = document.ToPdf(DiagramOptions(r => resultReport = r));
            string text = NormalizeText(PdfDocument.Load(new System.IO.MemoryStream(result.ToBytes())).ExtractText());
            Assert.Contains("Fit me fully", text);
            Assert.Contains("Overflows the block", text);
            Assert.Contains("Tiny frame", text);
            Assert.DoesNotContain(resultReport.Diagnostics, item => item.Code == "VISIO_DRAWING_TEXT_CLIPPED");
            Assert.Equal(before, document.ToVdx().Value);
        }
    }

    private static VisioPdfExportOptions DiagramOptions(Action<OfficeConversionReport>? onReport = null) => new() { Mode = VisioPdfProjectionMode.DiagramPages, OnReport = onReport };

    private static string NormalizeText(string text) => string.Join(" ", text.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries));

    private static IEnumerable<VisioDocument> Reopened(VisioDocument source) {
        yield return source;
        yield return VisioLegacyRoutes.LoadXml(new MemoryStream(source.ToVdx().Value)).Value;
        yield return VisioDocument.Load(new MemoryStream(source.ToBytes()));
    }
}
