using System.Text;
using global::ChartForgeX.Core;
using global::ChartForgeX.Primitives;
using global::ChartForgeX.Raster;
using global::ChartForgeX.SvgRaster;
using global::ChartForgeX.VisualArtifacts;
using OfficeIMO.ChartForgeX;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using OfficeIMO.Pdf;
using OfficeIMO.PowerPoint;
using OfficeIMO.Word;
using Xunit;
using OfficeIMO.Word.ChartForgeX;
using OfficeIMO.Excel.ChartForgeX;
using OfficeIMO.PowerPoint.ChartForgeX;
using OfficeIMO.Pdf.ChartForgeX;

namespace OfficeIMO.ChartForgeX.Tests;

public sealed partial class OfficeVisualIntegrationTests {
    [Fact]
    public void ConversionPreservesVectorPayloadDimensionsAccessibilityAndRegions() {
        VisualArtifact artifact = CreateArtifact();
        var options = new OfficeVisualConversionOptions { Width = OfficeLength.Points(360D) };

        OfficeVisualConversionResult result = artifact.ToOfficeVisual(options);

        Assert.True(result.SvgBytes.Length > 100);
        Assert.True(result.PlacementBytes.Length > 100);
        Assert.True(result.Width.ToPoints() == 360D);
        Assert.True(result.Height.ToPoints() > 0D);
        Assert.Equal("Quarterly service health across API and worker tiers.", result.AltText);
        Assert.Equal(result.Drawing.Width, result.Width.ToPoints(), 3);
        Assert.Equal(result.Drawing.Height, result.Height.ToPoints(), 3);
        Assert.Single(result.Regions);
        Assert.Equal("https://example.test/api", result.Regions[0].Href);
        Assert.NotNull(result.Regions[0].Width);
        Assert.True(result.Report.IsVector || result.Report.UnsupportedSvgFeatureCount > 0);
        Assert.Equal(OfficeImageFormat.Svg, result.PlacementFormat);
        OfficeConversionReport common = result.Report;
        OfficeDiagnostic regionDiagnostic = Assert.Single(common.Diagnostics,
            diagnostic => diagnostic.Code == OfficeDiagnosticCodes.VisualRegionLinksNotProjected);
        Assert.Equal(OfficeConversionLossKind.Omission, regionDiagnostic.LossKind);
        Assert.Equal("regions", regionDiagnostic.Location);
        Assert.True(common.HasLoss);
        Assert.ThrowsAny<OfficeConversionException>(() => common.ThrowIfLoss());
    }

    [Fact]
    public void RasterizeWhenNeededSelectsThePlacementPayloadReportedByConversion() {
        OfficeVisualConversionResult result = CreateArtifact().ToOfficeVisual(new OfficeVisualConversionOptions {
            SvgPolicy = OfficeVisualSvgPolicy.RasterizeWhenNeeded
        });

        if (result.Report.UsedRasterFallback) {
            Assert.Equal(OfficeImageFormat.Png, result.PlacementFormat);
            byte[] payload = result.PlacementBytes;
            Assert.Equal(0x89, payload[0]);
            Assert.Equal((byte)'P', payload[1]);
            Assert.Equal(SvgRasterizer.ToPng(result.SvgBytes), payload);
        } else {
            Assert.Equal(OfficeImageFormat.Svg, result.PlacementFormat);
            Assert.Contains("<svg", System.Text.Encoding.UTF8.GetString(result.PlacementBytes));
        }
    }

    [Fact]
    public void PortableSvgSourceSupportsCrossProcessAndPowerShellExchange() {
        byte[] svg = CreateArtifact().ToOfficeVisual().SvgBytes;
        var source = new OfficeVisualSource(svg) {
            Id = "portable-health",
            Title = "Portable Health",
            AltText = "Portable service health visual."
        };

        OfficeVisualConversionResult result = source.ToOfficeVisual(new OfficeVisualConversionOptions {
            Width = OfficeLength.Points(280D),
            SvgPolicy = OfficeVisualSvgPolicy.RasterizeWhenNeeded
        });

        Assert.Null(result.Artifact);
        Assert.Equal("portable-health", result.Id);
        Assert.Equal("Portable Health", result.Title);
        Assert.Equal("Portable service health visual.", result.AltText);
        Assert.Equal(280D, result.Width.ToPoints());
        Assert.True(result.PlacementBytes.Length > 100);

        var titledSource = new OfficeVisualSource(svg) { Id = "fallback-id", Title = "Accessible fallback title" };
        OfficeVisualConversionResult titledResult = titledSource.ToOfficeVisual();
        Assert.Equal("Accessible fallback title", titledResult.AltText);

        var markupSource = new OfficeVisualSource(System.Text.Encoding.UTF8.GetString(svg));
        Assert.Equal(svg, markupSource.SvgBytes);

        const string declaredUtf16 = "<?xml version=\"1.0\" encoding=\"utf-16\"?><svg xmlns='http://www.w3.org/2000/svg' width='20' height='10'><rect width='20' height='10'/></svg>";
        var declaredMarkupSource = new OfficeVisualSource(declaredUtf16);
        string normalizedMarkup = Encoding.UTF8.GetString(declaredMarkupSource.SvgBytes);
        Assert.DoesNotContain("encoding=", normalizedMarkup, StringComparison.OrdinalIgnoreCase);
        Assert.True(declaredMarkupSource.ToOfficeVisual().Report.IsVector);

        const string rectangularViewport = "<svg xmlns='http://www.w3.org/2000/svg' width='200' height='100' viewBox='0 0 100 100'><rect width='100' height='100' fill='#2563eb'/></svg>";
        OfficeVisualConversionResult rectangular = new OfficeVisualSource(rectangularViewport).ToOfficeVisual();
        Assert.Equal(150D, rectangular.Width.ToPoints(), 6);
        Assert.Equal(75D, rectangular.Height.ToPoints(), 6);
        Assert.Equal(150D, rectangular.Drawing.Width, 6);
        Assert.Equal(75D, rectangular.Drawing.Height, 6);
    }

    [Fact]
    public void VectorImportWithoutNaturalSizeUsesSvgViewportDimensions() {
        VisualArtifact artifact = CreateArtifact();
        artifact.NaturalSize = null;
        artifact.AddWatermarks(VisualWatermark.FromImage(
            CreateArtifact().ToPng(),
            "image/png"));

        OfficeVisualConversionResult result = artifact.ToOfficeVisual(new OfficeVisualConversionOptions {
            SvgPolicy = OfficeVisualSvgPolicy.RasterizeWhenNeeded
        });

        Assert.True(result.Report.IsVector);
        Assert.False(result.Report.UsedRasterFallback);
        Assert.Equal(OfficeImageFormat.Svg, result.PlacementFormat);
        Assert.Equal(result.Drawing.Width, result.Width.ToPoints(), 6);
        Assert.Equal(result.Drawing.Height, result.Height.ToPoints(), 6);
        Assert.Equal(7.5D, result.Regions[0].Left!.Value.ToPoints(), 6);

        OfficeVisualConversionResult widthOnly = artifact.ToOfficeVisual(new OfficeVisualConversionOptions {
            Width = OfficeLength.Points(300D),
            SvgPolicy = OfficeVisualSvgPolicy.RasterizeWhenNeeded
        });
        Assert.Equal(300D, widthOnly.Width.ToPoints(), 6);
        Assert.Equal(300D * result.Height.ToPoints() / result.Width.ToPoints(), widthOnly.Height.ToPoints(), 3);
    }

    [Fact]
    public void PortableSvgSourceUsesSafeViewportLimitsUnlessTrustedCallerOptsIn() {
        const string oversizedViewport = "<svg xmlns='http://www.w3.org/2000/svg' width='9000' height='1' viewBox='0 0 9000 1'><rect width='9000' height='1' fill='#2563eb'/></svg>";

        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => new OfficeVisualSource(oversizedViewport).ToOfficeVisual());

        OfficeVisualConversionResult trusted = new OfficeVisualSource(oversizedViewport).ToOfficeVisual(
            new OfficeVisualConversionOptions { MaxSvgViewportDimension = 9000D });
        Assert.Equal(6750D, trusted.Width.ToPoints(), 6);
        Assert.Equal(0.75D, trusted.Height.ToPoints(), 6);
        Assert.True(trusted.Report.IsVector);
    }

    [Fact]
    public void PortableSvgSourceRejectsPayloadsBeyondTheHardViewportLimitBeforeRasterFallback() {
        double oversizedDimension = OfficeSvgDrawingReaderOptions.MaxAllowedViewportDimension + 1D;
        string oversizedViewport = FormattableString.Invariant(
            $"<svg xmlns='http://www.w3.org/2000/svg' width='{oversizedDimension}' height='1' viewBox='0 0 {oversizedDimension} 1'><rect width='{oversizedDimension}' height='1' fill='#2563eb'/></svg>");
        var options = new OfficeVisualConversionOptions {
            MaxSvgElements = OfficeSvgDrawingReaderOptions.MaxAllowedElements,
            MaxSvgViewportDimension = OfficeSvgDrawingReaderOptions.MaxAllowedViewportDimension,
            MaxSvgViewportPixels = OfficeSvgDrawingReaderOptions.MaxAllowedViewportPixels
        };

        InvalidOperationException exception = Assert.Throws<InvalidOperationException>(
            () => new OfficeVisualSource(oversizedViewport).ToOfficeVisual(options));

        Assert.Contains("hard import safety limits", exception.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void PortableSvgSourceRasterizesSafeMarkupThatTheVectorImporterCannotProject() {
        const string partlyDegenerate = "<svg xmlns='http://www.w3.org/2000/svg' width='16' height='8'><polygon points='1,1 2,1 3,1'/><rect width='16' height='8' fill='#2563eb'/></svg>";

        OfficeVisualConversionResult result = new OfficeVisualSource(partlyDegenerate).ToOfficeVisual(
            new OfficeVisualConversionOptions { SvgPolicy = OfficeVisualSvgPolicy.RasterizeWhenNeeded });

        Assert.True(result.Report.UsedRasterFallback);
        Assert.Equal(OfficeImageFormat.Png, result.PlacementFormat);
        OfficeDiagnostic diagnostic = Assert.Single(result.Report.Diagnostics);
        Assert.Equal(OfficeDiagnosticCodes.SvgRasterFallback, diagnostic.Code);
        Assert.Equal(OfficeConversionLossKind.Approximation, diagnostic.LossKind);
        Assert.ThrowsAny<OfficeConversionException>(() => result.Report.ThrowIfLoss());
    }

    [Fact]
    public void PortableSvgSourceRasterizesSafeDegenerateGeometryThatCannotBeVectorProjected() {
        const string degeneratePolygon = "<svg xmlns='http://www.w3.org/2000/svg' width='16' height='8'><polygon points='1,1 2,1 3,1'/></svg>";

        OfficeVisualConversionResult result = new OfficeVisualSource(degeneratePolygon).ToOfficeVisual(
            new OfficeVisualConversionOptions {
                SvgPolicy = OfficeVisualSvgPolicy.RasterizeWhenNeeded,
                RenderOptions = new VisualArtifactRenderOptions { Raster = new RasterImageOptions { Dpi = 144 } }
            });

        Assert.True(result.Report.UsedRasterFallback);
        Assert.Equal(OfficeImageFormat.Png, result.PlacementFormat);
        var bytes = result.PlacementBytes;
        var pixels = RasterImageDecoder.Decode(bytes);
        Assert.Equal(16, pixels.Width);
        Assert.Equal(8, pixels.Height);
        Assert.Equal(12D, result.Width.ToPoints(), 6);
        Assert.Equal(6D, result.Height.ToPoints(), 6);
        Assert.Equal(5669U, PngPixelsPerMeter(bytes));
    }

    [Fact]
    public void PortableSvgSourceRejectsOverNestedMarkupBeforeRasterFallback() {
        var svg = new StringBuilder("<svg xmlns='http://www.w3.org/2000/svg' width='16' height='8'>");
        for (int index = 0; index < 130; index++) svg.Append("<g>");
        svg.Append("<rect width='16' height='8'/>");
        for (int index = 0; index < 130; index++) svg.Append("</g>");
        svg.Append("</svg>");

        InvalidOperationException exception = Assert.Throws<InvalidOperationException>(() =>
            new OfficeVisualSource(svg.ToString()).ToOfficeVisual(
                new OfficeVisualConversionOptions { SvgPolicy = OfficeVisualSvgPolicy.RasterizeWhenNeeded }));

        Assert.Contains("hard import safety limits", exception.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void PortableSvgSourceRejectsOverBudgetPathBeforeRasterFallback() {
        var svg = new StringBuilder("<svg xmlns='http://www.w3.org/2000/svg' width='16' height='8'><path d='M0 0");
        for (int index = 0; index < 250_001; index++) svg.Append(" L1 1");
        svg.Append("'/></svg>");

        InvalidOperationException exception = Assert.Throws<InvalidOperationException>(() =>
            new OfficeVisualSource(svg.ToString()).ToOfficeVisual(
                new OfficeVisualConversionOptions { SvgPolicy = OfficeVisualSvgPolicy.RasterizeWhenNeeded }));

        Assert.Contains("hard import safety limits", exception.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void PortableSvgSourceRejectsOverBudgetClipPathDefinitionBeforeRasterFallback() {
        var svg = new StringBuilder("<svg xmlns='http://www.w3.org/2000/svg' width='16' height='8'><defs><clipPath id='clip'><path d='M0 0");
        for (int index = 0; index < 250_000; index++) svg.Append(" L1 1");
        svg.Append("'/></clipPath></defs><rect width='16' height='8' clip-path='url(#clip)'/></svg>");

        InvalidOperationException exception = Assert.Throws<InvalidOperationException>(() =>
            new OfficeVisualSource(svg.ToString()).ToOfficeVisual(
                new OfficeVisualConversionOptions { SvgPolicy = OfficeVisualSvgPolicy.RasterizeWhenNeeded }));

        Assert.Contains("hard import safety limits", exception.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void PlacementCreatesReadableWordExcelPowerPointAndPdfPackages() {
        string folder = Path.Combine(Path.GetTempPath(), "OfficeIMO-ChartForgeX-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(folder);
        try {
            VisualWatermark imageWatermark = VisualWatermark.FromImage(
                CreateArtifact().ToPng(),
                "image/png");
            imageWatermark.Width = 18D;
            imageWatermark.Height = 18D;
            imageWatermark.Padding = 8D;
            OfficeVisualConversionResult visual = CreateArtifact()
                .AddWatermarks(VisualWatermark.FromText("INTERNAL"), imageWatermark).ToOfficeVisual(
                new OfficeVisualConversionOptions {
                    Width = OfficeLength.Points(300D)
                });
            string wordPath = Path.Combine(folder, "visual.docx");
            string excelPath = Path.Combine(folder, "visual.xlsx");
            string powerPointPath = Path.Combine(folder, "visual.pptx");
            string pdfPath = Path.Combine(folder, "visual.pdf");

            using (WordDocument document = WordDocument.Create(wordPath)) {
                document.AddParagraph().AddVisualArtifact(visual);
                document.Save();
            }

            using (ExcelDocument workbook = ExcelDocument.Create(excelPath)) {
                ExcelSheet sheet = workbook.AddSheet("Dashboard");
                sheet.AddVisualArtifact(2, 2, visual);
                workbook.Save();
            }

            using (PowerPointDocument presentation = PowerPointDocument.Create(powerPointPath)) {
                presentation.AddSlide().AddVisualArtifact(visual, OfficeLength.Points(36D), OfficeLength.Points(54D));
                presentation.Save();
            }

            PdfDocument pdfDocument = PdfDocument.Create(_ => { });
            pdfDocument.AddVisualArtifact(visual).Save(pdfPath);

            using (WordDocument document = WordDocument.Load(wordPath)) {
                Assert.Single(document.Images);
            }
            using (ExcelDocument workbook = ExcelDocument.Load(excelPath)) {
                Assert.Single(workbook.Sheets[0].Images);
            }
            using (PowerPointDocument presentation = PowerPointDocument.Load(powerPointPath)) {
                Assert.Single(presentation.Slides[0].Images);
            }
            byte[] pdf = File.ReadAllBytes(pdfPath);
            Assert.True(pdf.Length > 100);
            Assert.Equal("%PDF", System.Text.Encoding.ASCII.GetString(pdf, 0, 4));
            Assert.Single(PdfDocument.Load(new System.IO.MemoryStream(pdf)).Pages);
        } finally {
            if (Directory.Exists(folder)) Directory.Delete(folder, recursive: true);
        }
    }

    [Fact]
    public void PdfPlacementCarriesGeneratedAlternativeTextWithoutMutatingCallerStyle() {
        OfficeVisualConversionResult visual = CreateArtifact().ToOfficeVisual(new OfficeVisualConversionOptions {
            Width = OfficeLength.Points(300D)
        });
        var style = new PdfDrawingStyle { SpacingBefore = global::OfficeIMO.OfficeLength.Points(6D) };

        byte[] pdf = PdfDocument.Create(
                _ => { },
                new PdfCreateOptions { CompressContentStreams = false }.EnableTaggedPdfCatalogMarkers())
            .AddVisualArtifact(visual, style: style)
            .ToBytes();
        string content = Encoding.ASCII.GetString(pdf);

        Assert.Null(style.AltText);
        Assert.Contains(
            "/Figure << /Alt <517561727465726C792073657276696365206865616C7468206163726F73732041504920616E6420776F726B65722074696572732E>",
            content,
            StringComparison.Ordinal);
    }

    [Fact]
    public void DecorativeArtifactUsesPdfArtifactStructureByDefault() {
        VisualArtifact artifact = CreateArtifact();
        artifact.Accessibility.IsDecorative = true;
        OfficeVisualConversionResult visual = artifact.ToOfficeVisual(new OfficeVisualConversionOptions { Width = OfficeLength.Points(300D) });

        byte[] pdf = PdfDocument.Create(
                _ => { },
                new PdfCreateOptions { CompressContentStreams = false }.EnableTaggedPdfCatalogMarkers())
            .AddVisualArtifact(visual, style: new PdfDrawingStyle { SpacingBefore = global::OfficeIMO.OfficeLength.Points(6D) })
            .ToBytes();
        string content = Encoding.ASCII.GetString(pdf);

        Assert.True(visual.Decorative);
        Assert.Empty(visual.AltText);
        Assert.Contains("/Artifact", content, StringComparison.Ordinal);
        Assert.DoesNotContain("/Figure << /Alt", content, StringComparison.Ordinal);
    }

    [Fact]
    public void DecorativeArtifactMarksPowerPointImageWithoutInformativeMetadata() {
        VisualArtifact artifact = CreateArtifact();
        artifact.Accessibility.IsDecorative = true;
        OfficeVisualConversionResult visual = artifact.ToOfficeVisual(new OfficeVisualConversionOptions { Width = OfficeLength.Points(300D) });
        string path = Path.Combine(Path.GetTempPath(), "OfficeIMO-ChartForgeX-decorative-" + Guid.NewGuid().ToString("N") + ".pptx");
        string wordPath = Path.ChangeExtension(path, ".docx");
        try {
            using var presentation = PowerPointDocument.Create(path);
            PowerPointImage picture = presentation.AddSlide().AddVisualArtifact(visual, OfficeLength.Points(36D), OfficeLength.Points(54D));

            Assert.True(picture.Decorative);
            Assert.Null(picture.AltTextTitle);
            Assert.Null(picture.AltText);

            using var document = WordDocument.Create(wordPath);
            WordImage image = document.AddParagraph().AddVisualArtifact(visual);
            Assert.Null(image.AltTextTitle);
            Assert.True(string.IsNullOrEmpty(image.AltText));
        } finally {
            if (File.Exists(path)) File.Delete(path);
            if (File.Exists(wordPath)) File.Delete(wordPath);
        }
    }

    [Fact]
    public void PowerPointPlacementSupportsOffSlideCoordinatesAndPreservesUniquePictureNames() {
        OfficeVisualConversionResult visual = CreateArtifact().ToOfficeVisual(new OfficeVisualConversionOptions { Width = OfficeLength.Points(300D) });
        string path = Path.Combine(Path.GetTempPath(), "OfficeIMO-ChartForgeX-placement-" + Guid.NewGuid().ToString("N") + ".pptx");
        try {
            using (var presentation = PowerPointDocument.Create(path)) {
                PowerPointSlide slide = presentation.AddSlide();
                PowerPointImage first = slide.AddVisualArtifact(visual, OfficeLength.Points(-24D), OfficeLength.Points(-12D));
                PowerPointImage second = slide.AddVisualArtifact(visual, OfficeLength.Points(36D), OfficeLength.Points(54D));

                Assert.NotEqual(first.Name, second.Name);
                presentation.Save();
            }

            using PowerPointDocument loaded = PowerPointDocument.Load(path);
            PowerPointImage[] pictures = loaded.Slides[0].Images.ToArray();
            Assert.Equal(2, pictures.Length);
            Assert.Equal(-24D, pictures[0].Left.ToPoints(), 6);
            Assert.Equal(-12D, pictures[0].Top.ToPoints(), 6);
            Assert.False(string.IsNullOrWhiteSpace(pictures[0].Name));
            Assert.False(string.IsNullOrWhiteSpace(pictures[1].Name));
            Assert.NotEqual(pictures[0].Name, pictures[1].Name);
        } finally {
            if (File.Exists(path)) File.Delete(path);
        }
    }

    [Fact]
    public void ExcelPlacementPreservesUniquePictureNamesAndUsesArtifactTitleAsMetadata() {
        OfficeVisualConversionResult visual = CreateArtifact().ToOfficeVisual(new OfficeVisualConversionOptions { Width = OfficeLength.Points(300D) });
        string path = Path.Combine(Path.GetTempPath(), "OfficeIMO-ChartForgeX-excel-placement-" + Guid.NewGuid().ToString("N") + ".xlsx");
        try {
            using (var workbook = ExcelDocument.Create(path)) {
                ExcelSheet sheet = workbook.AddSheet("Dashboard");
                ExcelImage first = sheet.AddVisualArtifact(2, 2, visual);
                ExcelImage second = sheet.AddVisualArtifact(20, 2, visual);

                Assert.NotEqual(first.Name, second.Name);
                Assert.Equal(visual.Title, first.AltTextTitle);
                Assert.Equal(visual.Title, second.AltTextTitle);
                workbook.Save();
            }

            using ExcelDocument loaded = ExcelDocument.Load(path);
            ExcelImage[] images = loaded.Sheets[0].Images.ToArray();
            Assert.Equal(2, images.Length);
            Assert.NotEqual(images[0].Name, images[1].Name);
            Assert.All(images, image => Assert.Equal(visual.Title, image.AltTextTitle));
        } finally {
            if (File.Exists(path)) File.Delete(path);
        }
    }

    [Fact]
    public void PdfPlacementRasterizesUnsupportedEffectGroupsOrFailsClosed() {
        const string blendedSvg = "<svg xmlns='http://www.w3.org/2000/svg' width='120' height='80' viewBox='0 0 120 80'><rect width='120' height='80' fill='#ffffff'/><g style='mix-blend-mode:multiply'><rect x='10' y='10' width='70' height='50' fill='#ef4444'/><rect x='40' y='20' width='70' height='50' fill='#2563eb'/></g></svg>";
        const string maskedSvg = "<svg xmlns='http://www.w3.org/2000/svg' width='120' height='80' viewBox='0 0 120 80'><defs><mask id='fade' maskUnits='userSpaceOnUse' x='0' y='0' width='120' height='80'><rect width='60' height='80' fill='white'/></mask></defs><rect width='120' height='80' fill='#2563eb' mask='url(#fade)'/></svg>";
        foreach (string svg in new[] { blendedSvg, maskedSvg }) {
            var source = new OfficeVisualSource(svg) { AltText = "Effect-group visual" };
            OfficeVisualConversionResult preserved = source.ToOfficeVisual(new OfficeVisualConversionOptions { SvgPolicy = OfficeVisualSvgPolicy.PreserveVector });
            Assert.Contains(preserved.Drawing.Elements, element => element is OfficeDrawingEffectGroup);
            OfficeRasterImage expected = OfficeDrawingRasterRenderer.Render(preserved.Drawing, scale: 96D / 72D);

            byte[] pdf = PdfDocument.Create(_ => { }, new PdfCreateOptions { CompressContentStreams = false })
                .AddVisualArtifact(preserved)
                .ToBytes();
            Assert.Equal("%PDF", Encoding.ASCII.GetString(pdf, 0, 4));
            Assert.Contains("/Subtype /Image", Encoding.ASCII.GetString(pdf), StringComparison.Ordinal);
            PdfExtractedImage embedded = Assert.Single(PdfDocument.Load(new System.IO.MemoryStream(pdf)).Images.Extract());
            Assert.True(OfficeRasterImageDecoder.TryDecode(embedded.Bytes, out OfficeRasterImage? actual));
            Assert.NotNull(actual);
            Assert.Equal(expected.Width, actual!.Width);
            Assert.Equal(expected.Height, actual.Height);
            Assert.True(expected.GetPixels().SequenceEqual(actual.GetPixels()), "PDF fallback pixels should come from the effect-capable OfficeDrawing raster renderer.");
        }

        var requiredSource = new OfficeVisualSource(blendedSvg);
        OfficeVisualConversionResult required = requiredSource.ToOfficeVisual(new OfficeVisualConversionOptions { SvgPolicy = OfficeVisualSvgPolicy.PreserveVector, LossPolicy = OfficeLossPolicy.Fail });
        Assert.Throws<OfficeConversionException>(() => PdfDocument.Create(_ => { }).AddVisualArtifact(required));
    }

    [Fact]
    public void SymbolUseGroupsRemainVectorAndCanBeWrittenToPdfBytes() {
        const string svg = "<svg xmlns=\"http://www.w3.org/2000/svg\" width=\"120\" height=\"80\" viewBox=\"0 0 120 80\"><defs><symbol id=\"badge\" viewBox=\"0 0 40 30\"><rect width=\"40\" height=\"30\" rx=\"4\" fill=\"#2563eb\"/><text x=\"20\" y=\"19\" text-anchor=\"middle\" fill=\"white\">OK</text></symbol></defs><use href=\"#badge\" x=\"20\" y=\"15\" width=\"80\" height=\"50\"/></svg>";
        var source = new OfficeVisualSource(svg) {
            AltText = "Reusable status badge"
        };

        OfficeVisualConversionResult visual = source.ToOfficeVisual(new OfficeVisualConversionOptions {
            SvgPolicy = OfficeVisualSvgPolicy.PreserveVector, LossPolicy = OfficeLossPolicy.Fail
        });

        Assert.Contains(
            visual.Drawing.Elements,
            element => element is OfficeDrawingGroup || element is OfficeDrawingEffectGroup);
        byte[] pdf = PdfDocument.Create(_ => { }, new PdfCreateOptions { CompressContentStreams = false })
            .AddVisualArtifact(visual)
            .ToBytes();
        Assert.Equal("%PDF", Encoding.ASCII.GetString(pdf, 0, 4));
    }

    [Fact]
    public void ConversionOptionsRejectInvalidSizingAndSvgLimits() {
        Assert.Throws<ArgumentException>(() => new OfficeVisualConversionOptions { Culture = System.Globalization.CultureInfo.InvariantCulture }.Validate());
        Assert.Throws<ArgumentOutOfRangeException>(() => new OfficeVisualConversionOptions { Dpi = 0D }.Validate());
        Assert.Throws<ArgumentOutOfRangeException>(() => new OfficeVisualConversionOptions { Width = OfficeLength.Zero }.Validate());
        Assert.Throws<ArgumentOutOfRangeException>(() => new OfficeVisualConversionOptions { MaxSvgElements = 0 }.Validate());
        Assert.Throws<ArgumentOutOfRangeException>(() => new OfficeVisualConversionOptions { MaxSvgViewportDimension = 0D }.Validate());
        Assert.Throws<ArgumentOutOfRangeException>(() => new OfficeVisualConversionOptions { MaxSvgViewportDimension = OfficeSvgDrawingReaderOptions.MaxAllowedViewportDimension + 1D }.Validate());
        Assert.Throws<ArgumentOutOfRangeException>(() => new OfficeVisualConversionOptions { MaxSvgViewportPixels = OfficeSvgDrawingReaderOptions.MaxAllowedViewportPixels + 1D }.Validate());
        Assert.Throws<ArgumentOutOfRangeException>(() => new OfficeVisualConversionOptions { SvgPolicy = (OfficeVisualSvgPolicy)999 }.Validate());
    }

    private static VisualArtifact CreateArtifact() {
        var table = TableArtifact.Create("service-health")
            .Title("Service Health")
            .Subtitle("Current production status")
            .AddColumn("service", "Service")
            .AddColumn("state", "State", TableArtifactColumnType.Status)
            .AddRow("api", "API", "Healthy")
            .AddRow("worker", "Worker", "Warning");
        VisualArtifact artifact = table.ToVisualArtifact();
        artifact.Accessibility.TextAlternative(
            "Service health",
            "Quarterly service health across API and worker tiers.",
            "en");
        artifact.Regions.Add(new VisualArtifactRegion {
            Id = "api",
            Kind = "row",
            Label = "API",
            AlternativeText = "API service details",
            Href = "https://example.test/api",
            Bounds = new ChartRect(10D, 40D, 160D, 24D)
        });
        return artifact;
    }
}
