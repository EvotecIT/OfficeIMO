using OfficeIMO.Drawing;
using System.Text;

namespace OfficeIMO.OneNote.Tests;

public sealed partial class OneNoteRenderingTests {
    [Fact]
    public void OneNotePage_PublicRasterExportHonorsEncodedByteLimitAndCancellation() {
        var page = new OneNotePage {
            Title = "Bounded",
            PageSize = OneNotePageSize.IndexCard
        };
        var options = new OneNotePageRenderingOptions {
            MaxOutputBytes = 8L
        };

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
            page.ToImage(options));

        Assert.Equal(nameof(OfficeImageExportOptions.MaxOutputBytes), exception.LimitName);
        var imageOptions1 = new OneNotePageRenderingOptions();
        Assert.Throws<OperationCanceledException>(() =>
            page.ToImage(imageOptions1, cancellationToken: new System.Threading.CancellationToken(canceled: true)));
    }

    [Theory]
    [InlineData("testOneNote2016.one")]
    [InlineData("testOneNoteFromOffice365.one")]
    [InlineData("handwriting_recognition.one")]
    public void LoadedProducerFixturesExportDeterministicallyToBoundedRasterAndVectorSurfaces(string fixtureName) {
        OneNoteSection section = OneNoteSection.Load(Path.Combine(AppContext.BaseDirectory, "Fixtures", fixtureName));
        OneNotePage page = Assert.IsType<OneNotePage>(section.Pages.FirstOrDefault());
        var options = new OneNotePageRenderingOptions {
            Scale = 0.25D,
            MaxRasterPixels = 2_000_000L
        };

        OfficeImageExportResult firstPng = page.ToImage(options);
        OfficeImageExportResult secondPng = page.ToImage(options);
        options.Format = OfficeImageExportFormat.Svg;
        OfficeImageExportResult svg = page.ToImage(options);

        Assert.Equal(firstPng.Bytes, secondPng.Bytes);
        Assert.True((long)firstPng.Width * firstPng.Height <= options.MaxRasterPixels);
        Assert.Equal(new byte[] { 137, 80, 78, 71 }, firstPng.Bytes.Take(4));
        Assert.Contains("<svg", Encoding.UTF8.GetString(svg.Bytes), StringComparison.Ordinal);
        Assert.DoesNotContain(firstPng.Diagnostics, diagnostic => diagnostic.Severity == OfficeImageExportDiagnosticSeverity.Error);
        Assert.DoesNotContain(svg.Diagnostics, diagnostic => diagnostic.Severity == OfficeImageExportDiagnosticSeverity.Error);
    }

    [Fact]
    public void DirectImageExportEnforcesRenderTimeout() {
        var page = new OneNotePage {
            PageSize = OneNotePageSize.Custom,
            WidthHalfInches = 2D,
            HeightHalfInches = 2D
        };
        var options = new OneNotePageRenderingOptions {
            Content = OneNotePageContent.All & ~OneNotePageContent.Title,
            RenderTimeout = TimeSpan.FromTicks(1),
            Format = OfficeImageExportFormat.Svg
        };

        Assert.Throws<OfficeImageExportTimeoutException>(() =>
            page.ToImage(options));
    }

    [Fact]
    public void PageRendererProjectsRichTextImageInkMathTableAndAttachments() {
        OneNotePage page = CreateVisualPage();

        OneNotePageVisualSnapshot snapshot = OneNotePageRenderer.CreateSnapshot(page, new OneNotePageRenderingOptions {
            AutomaticPageWidth = OfficeLength.Points(360D),
            AutomaticPageHeight = OfficeLength.Points(420D)
        });

        Assert.Equal(216D, snapshot.Drawing.Width);
        Assert.Equal(360D, snapshot.Drawing.Height);
        Assert.NotEmpty(snapshot.Drawing.Elements);
        Assert.Contains(snapshot.Drawing.Elements, element => element is OfficeDrawingImage);
        Assert.Contains(snapshot.Drawing.Elements, element => element is OfficeDrawingShape);
        Assert.Contains(snapshot.Drawing.Elements, element => element is OfficeDrawingText || element is OfficeDrawingRichText);
        Assert.DoesNotContain(snapshot.Diagnostics, diagnostic => diagnostic.Severity == OfficeImageExportDiagnosticSeverity.Error);
    }

    [Fact]
    public void PageExportsPngJpegTiffSvgAndWebpThroughSharedDrawingEncoders() {
        OneNotePage page = CreateVisualPage();

        var imageOptions2 = new OneNotePageRenderingOptions();
        imageOptions2.Scale = 0.25D;
        imageOptions2.Format = OfficeImageExportFormat.Png;
        OfficeImageExportResult png = page.ToImage(imageOptions2);
        var imageOptions3 = new OneNotePageRenderingOptions();
        imageOptions3.Scale = 0.25D;
        imageOptions3.Format = OfficeImageExportFormat.Jpeg;
        OfficeImageExportResult jpeg = page.ToImage(imageOptions3);
        var imageOptions4 = new OneNotePageRenderingOptions();
        imageOptions4.Scale = 0.25D;
        imageOptions4.Format = OfficeImageExportFormat.Tiff;
        OfficeImageExportResult tiff = page.ToImage(imageOptions4);
        var imageOptions5 = new OneNotePageRenderingOptions();
        imageOptions5.Scale = 0.25D;
        imageOptions5.Format = OfficeImageExportFormat.Svg;
        OfficeImageExportResult svg = page.ToImage(imageOptions5);
        var imageOptions6 = new OneNotePageRenderingOptions();
        imageOptions6.Scale = 0.25D;
        imageOptions6.Format = OfficeImageExportFormat.Webp;
        OfficeImageExportResult webp = page.ToImage(imageOptions6);

        Assert.Equal(new byte[] { 137, 80, 78, 71 }, png.Bytes.Take(4));
        Assert.Equal(new byte[] { 0xFF, 0xD8 }, jpeg.Bytes.Take(2));
        Assert.Equal("II", Encoding.ASCII.GetString(tiff.Bytes, 0, 2));
        Assert.Contains("<svg", Encoding.UTF8.GetString(svg.Bytes), StringComparison.Ordinal);
        Assert.Equal("RIFF", Encoding.ASCII.GetString(webp.Bytes, 0, 4));
        Assert.Equal("WEBP", Encoding.ASCII.GetString(webp.Bytes, 8, 4));
        Assert.All(new[] { png, jpeg, tiff, svg, webp }, result => {
            Assert.True(result.Width > 0);
            Assert.True(result.Height > 0);
            Assert.True(result.Bytes.Length > 20);
        });
    }

    [Fact]
    public void PageFitWithinAndAttachmentOptionsApplyToRasterAndSvg() {
        OneNotePage page = CreateVisualPage();

        var imageOptions7 = new OneNotePageRenderingOptions();
        imageOptions7.Scale = 2D;
        imageOptions7.MaxOutputWidth = 180;
        imageOptions7.MaxOutputHeight = 180;
        imageOptions7.Format = OfficeImageExportFormat.Png;
        OfficeImageExportResult png = page.ToImage(imageOptions7);
        var imageOptions8 = new OneNotePageRenderingOptions();
        imageOptions8.Scale = 2D;
        imageOptions8.MaxOutputWidth = 180;
        imageOptions8.MaxOutputHeight = 180;
        imageOptions8.Format = OfficeImageExportFormat.Svg;
        OfficeImageExportResult svg = page.ToImage(imageOptions8);

        Assert.Equal((png.Width, png.Height), (svg.Width, svg.Height));
        Assert.True(png.Width <= 180);
        Assert.True(png.Height <= 180);
    }

    [Fact]
    public void SectionAndNotebookBatchExportUseStablePageSelectionAndNames() {
        var section = new OneNoteSection { Name = "Visuals" };
        section.Pages.Add(CreateVisualPage("First"));
        section.Pages.Add(CreateVisualPage("Second"));
        var notebook = new OneNoteNotebook { Name = "Notebook" };
        notebook.Sections.Add(section);

        var byPosition = new OneNotePageRenderingOptions {
            PageSelector = OfficePageSelector.Parse("2"),
            Scale = 0.2D
        };
        IReadOnlyList<OfficeImageExportResult> sectionResults = section.ToImages(byPosition);
        var byTitle = new OneNotePageRenderingOptions {
            PageSelector = OfficePageSelector.Parse("second"),
            Scale = 0.2D
        };
        IReadOnlyList<OfficeImageExportResult> titleResults = section.ToImages(byTitle);
        var all = new OneNotePageRenderingOptions {
            Scale = 0.2D,
            Format = OfficeImageExportFormat.Svg,
            MaxDegreeOfParallelism = 2
        };
        IReadOnlyList<OfficeImageExportResult> notebookResults = notebook.ToImages(all);

        Assert.Equal("Second", Assert.Single(sectionResults).Name);
        Assert.Equal("Second", Assert.Single(titleResults).Name);
        Assert.Equal(2, notebookResults.Count);
        Assert.Equal(new[] { "First", "Second" }, notebookResults.Select(result => result.Name));
        Assert.All(notebookResults, result => Assert.Contains("Notebook/Visuals", result.Source, StringComparison.Ordinal));
    }

    [Fact]
    public void ExportRejectsSelectionsAndSettingsItCannotHonour() {
        var section = new OneNoteSection { Name = "Visuals" };
        section.Pages.Add(CreateVisualPage("First"));
        OneNotePage page = section.Pages[0];

        Assert.Throws<ArgumentException>(() =>
            section.ToImages(new OneNotePageRenderingOptions { PageSelector = OfficePageSelector.Parse("Missing") }));
        Assert.Throws<ArgumentException>(() =>
            page.ToImage(new OneNotePageRenderingOptions { PageSelector = OfficePageSelector.Parse("1") }));
        Assert.Throws<ArgumentException>(() =>
            page.ToImage(new OneNotePageRenderingOptions { Format = OfficeImageExportFormat.Svg, SvgTextAsPaths = true }));
        var scaledMath = new OneNotePageRenderingOptions();
        scaledMath.Math.Scale = 2D;
        Assert.Throws<ArgumentOutOfRangeException>(() => page.ToImage(scaledMath));
    }

    [Fact]
    public void AutomaticCanvasExpandsPastStoredDimensionsToIncludeAbsoluteInk() {
        var page = new OneNotePage { WidthHalfInches = 8D, HeightHalfInches = 8D, PageSize = OneNotePageSize.Automatic };
        var ink = new OneNoteInk { Layout = new OneNoteLayout { XHalfInches = 0D, YHalfInches = 0D } };
        ink.Ink.Add(new OfficeInkStroke().AddPoint(1D, 12D).AddPoint(2D, 13D));
        page.DirectContent.Add(ink);

        OfficeDrawing drawing = page.ToDrawing();

        Assert.True(drawing.Height >= 13D * OneNotePageRenderer.PointsPerHalfInch);
        Assert.True(drawing.Elements.Count(element => element is OfficeDrawingShape) > 1);
    }

    [Fact]
    public void FlowInkAndStandaloneMathStayWithinTheirAllocatedOutlineWidth() {
        var page = new OneNotePage { PageSize = OneNotePageSize.IndexCard };
        var outline = new OneNoteOutline { Layout = new OneNoteLayout { XHalfInches = 0.25D, YHalfInches = 0.5D, WidthHalfInches = 1D } };
        var ink = new OneNoteInk();
        ink.Ink.Add(new OfficeInkStroke().AddPoint(0D, 0.2D).AddPoint(4D, 0.2D));
        outline.Children.Add(ink);
        outline.Children.Add(new OneNoteMath().Expression(OfficeMath.Identifier("MMMMMMMMMMMM")));
        page.Outlines.Add(outline);

        OneNotePageVisualSnapshot snapshot = OneNotePageRenderer.CreateSnapshot(page);
        OfficeDrawingShape line = Assert.Single(snapshot.Drawing.Elements.OfType<OfficeDrawingShape>(),
            shape => shape.Shape.Kind == OfficeShapeKind.Line);
        OfficeDrawingText fallback = Assert.Single(snapshot.Drawing.Elements.OfType<OfficeDrawingText>());
        double outlineLeft = 0.25D * OneNotePageRenderer.PointsPerHalfInch;
        double outlineRight = outlineLeft + OneNotePageRenderer.PointsPerHalfInch;

        Assert.True(line.X + line.Shape.Width <= outlineRight + 0.001D);
        Assert.True(fallback.X + fallback.Width <= outlineRight + 0.001D);
        Assert.Contains(snapshot.Diagnostics, diagnostic => diagnostic.Code == "ONENOTE_RENDER_MATH_CLIPPED");
    }

    [Fact]
    public void RasterExportLimitsLargeNativeCanvasesWithoutAllocatingTheRequestedSurface() {
        var page = new OneNotePage {
            PageSize = OneNotePageSize.Custom,
            WidthHalfInches = 100000D / OneNotePageRenderer.PointsPerHalfInch,
            HeightHalfInches = 100000D / OneNotePageRenderer.PointsPerHalfInch
        };
        var options = new OneNotePageRenderingOptions { Scale = 1D, MaxRasterPixels = 10_000L };

        OfficeImageExportResult result = OneNotePageImageRenderer.Render(page, options);

        Assert.Equal(100, result.Width);
        Assert.Equal(100, result.Height);
        Assert.Contains(result.Diagnostics, diagnostic => diagnostic.Code == OfficeImageExportDiagnosticCodes.RasterScaleReduced);
    }

    [Fact]
    public void DirectSvgExportRendersNinetySixPixelsPerInchAtScaleOne() {
        var page = new OneNotePage {
            PageSize = OneNotePageSize.Custom,
            WidthHalfInches = 2D,
            HeightHalfInches = 2D
        };
        var options = new OneNotePageRenderingOptions {
            Content = OneNotePageContent.All & ~OneNotePageContent.Title,
            Format = OfficeImageExportFormat.Svg
        };

        OfficeImageExportResult result = page.ToImage(options);

        Assert.Equal(96, result.Width);
        Assert.Equal(96, result.Height);
    }

    [Fact]
    public void RasterLimitReducesEncodedDensityWithTheRenderedOneNoteScale() {
        var page = new OneNotePage {
            PageSize = OneNotePageSize.Custom,
            WidthHalfInches = 100D / OneNotePageRenderer.PointsPerHalfInch,
            HeightHalfInches = 100D / OneNotePageRenderer.PointsPerHalfInch
        };
        var options = new OneNotePageRenderingOptions {
            Content = OneNotePageContent.All & ~OneNotePageContent.Title,
            Scale = 1.5D,
            MaxRasterPixels = 2_500L
        };

        OfficeImageExportResult result = page.ToImage(options);
        options.MaxRasterPixels = OfficeImageExportOptions.DefaultMaxRasterPixels;
        OfficeImageExportResult unlimited = page.ToImage(options);

        Assert.Equal(200, unlimited.Width);
        Assert.Equal(50, result.Width);
        Assert.Equal(50, result.Height);
        Assert.InRange(result.DpiX, unlimited.DpiX / 4D - 0.05D, unlimited.DpiX / 4D + 0.05D);
        Assert.InRange(result.DpiY, unlimited.DpiY / 4D - 0.05D, unlimited.DpiY / 4D + 0.05D);
        Assert.Contains(
            result.Diagnostics,
            diagnostic => diagnostic.Code == OfficeImageExportDiagnosticCodes.RasterScaleReduced);
    }

    [Fact]
    public void WebpExportAlsoHonorsTheCodecDimensionLimit() {
        var page = new OneNotePage {
            PageSize = OneNotePageSize.Custom,
            WidthHalfInches = 20_000D / OneNotePageRenderer.PointsPerHalfInch,
            HeightHalfInches = 1D
        };
        var options = new OneNotePageRenderingOptions {
            Content = OneNotePageContent.All & ~OneNotePageContent.Title,
            Scale = 1D,
            MaxRasterPixels = 1_000_000L,
            Format = OfficeImageExportFormat.Webp
        };

        OfficeImageExportResult result = OneNotePageImageRenderer.Render(page, options);

        int maximumDimension = OfficeRasterImageEncoder.GetMaximumDimension(OfficeImageExportFormat.Webp);
        Assert.Equal(maximumDimension, result.Width);
        Assert.True(result.Height <= maximumDimension);
        Assert.True(OfficeWebpCodec.IsWebp(result.Bytes));
        Assert.Contains(result.Diagnostics, diagnostic => diagnostic.Code == OfficeImageExportDiagnosticCodes.RasterScaleReduced);
    }

    [Fact]
    public void JpegExportAlsoHonorsTheEncoderDimensionLimit() {
        var page = new OneNotePage {
            PageSize = OneNotePageSize.Custom,
            WidthHalfInches = 70_000D / OneNotePageRenderer.PointsPerHalfInch,
            HeightHalfInches = 1D / OneNotePageRenderer.PointsPerHalfInch
        };
        var options = new OneNotePageRenderingOptions {
            Content = OneNotePageContent.All & ~OneNotePageContent.Title,
            Scale = 1D,
            MaxRasterPixels = 100_000_000L,
            Format = OfficeImageExportFormat.Jpeg
        };

        OfficeImageExportResult result = OneNotePageImageRenderer.Render(page, options);

        Assert.Equal(OfficeRasterImageEncoder.GetMaximumDimension(OfficeImageExportFormat.Jpeg), result.Width);
        Assert.Equal(1, result.Height);
        Assert.Equal(new byte[] { 0xFF, 0xD8 }, result.Bytes.Take(2));
        Assert.Contains(result.Diagnostics, diagnostic => diagnostic.Code == OfficeImageExportDiagnosticCodes.RasterScaleReduced);
    }

    [Fact]
    public void JpegScaleLimitAlsoHonorsTheEncoderByteCeiling() {
        var options = new OneNotePageRenderingOptions {
            Scale = 1D,
            MaxRasterPixels = 100_000_000L
        };

        OfficeRasterScaleLimit limit = OneNotePageImageRenderer.ResolveRasterScaleLimit(
            6_000D,
            6_000D,
            OfficeImageExportFormat.Jpeg,
            options);

        Assert.True(limit.WasLimited);
        Assert.True(limit.PixelCount <= OfficeRasterImageEncoder.GetMaximumPixelCount(OfficeImageExportFormat.Jpeg));
        Assert.True(limit.PixelWidth < 6_000);
        Assert.True(limit.PixelHeight < 6_000);
    }

    [Fact]
    public void RasterExportPaintsSupportedSvgSourceImagesWithoutFallback() {
        var page = new OneNotePage { PageSize = OneNotePageSize.IndexCard };
        page.DirectContent.Add(new OneNoteImage {
            FileName = "vector.svg",
            MediaType = "image/svg+xml",
            Layout = new OneNoteLayout { XHalfInches = 0.5, YHalfInches = 0.5, WidthHalfInches = 2, HeightHalfInches = 1 },
            Payload = OneNoteBinaryPayload.FromBytes(Encoding.UTF8.GetBytes("<svg xmlns=\"http://www.w3.org/2000/svg\" width=\"20\" height=\"10\"><rect width=\"20\" height=\"10\" fill=\"red\"/></svg>"))
        });

        var imageOptions12 = new OneNotePageRenderingOptions();
        imageOptions12.Scale = 0.25D;
        imageOptions12.Format = OfficeImageExportFormat.Png;
        OfficeImageExportResult result = page.ToImage(imageOptions12);
        Assert.DoesNotContain(result.Diagnostics, diagnostic => diagnostic.Code == OfficeImageExportDiagnosticCodes.SourceImageDecodeFallback);
        Assert.True(OfficeRasterImageDecoder.TryDecode(result.Bytes, out OfficeRasterImage? raster));
        Assert.NotNull(raster);
        Assert.Contains(raster!.GetPixels(), value => value != byte.MaxValue);
    }

    [Fact]
    public void SvgExportDecodesAndEmbedsTiffSourceImagesWithoutFallback() {
        byte[] sourceTiff = OfficeRasterImageEncoder.Encode(
            new OfficeRasterImage(8, 4, OfficeColor.CornflowerBlue),
            OfficeImageExportFormat.Tiff);
        var page = new OneNotePage { PageSize = OneNotePageSize.IndexCard };
        page.DirectContent.Add(new OneNoteImage {
            FileName = "scan.tiff",
            MediaType = "image/tiff",
            Layout = new OneNoteLayout { XHalfInches = 0.5, YHalfInches = 0.5, WidthHalfInches = 2, HeightHalfInches = 1 },
            Payload = OneNoteBinaryPayload.FromBytes(sourceTiff)
        });

        var imageOptions13 = new OneNotePageRenderingOptions();
        imageOptions13.Scale = 0.25D;
        imageOptions13.Format = OfficeImageExportFormat.Svg;
        OfficeImageExportResult result = page.ToImage(imageOptions13);
        string svg = Encoding.UTF8.GetString(result.Bytes);

        Assert.DoesNotContain(result.Diagnostics, diagnostic => diagnostic.Code == OfficeImageExportDiagnosticCodes.SourceImageDecodeFallback);
        Assert.Contains("data:image/png;base64,", svg, StringComparison.Ordinal);
        Assert.Contains("<image", svg, StringComparison.Ordinal);
    }

    [Fact]
    public void InlineMathParagraphKeepsListTagIndentAlignmentAndExplicitLines() {
        var page = new OneNotePage { PageSize = OneNotePageSize.IndexCard };
        var outline = new OneNoteOutline { Layout = new OneNoteLayout { XHalfInches = 0.25, YHalfInches = 1, WidthHalfInches = 4.5 } };
        var paragraph = new OneNoteParagraph {
            List = new OneNoteListInfo { Ordered = false, Level = 1 }
        };
        paragraph.Style.Alignment = OneNoteParagraphAlignment.Right;
        paragraph.Tags.Add(new OneNoteTag { IsCheckable = true, IsCompleted = false });
        paragraph.AddMath(OfficeMath.Fraction(OfficeMath.Number("1"), OfficeMath.Number("2")));
        paragraph.Runs.Add(new OneNoteTextRun { Text = " value\nNext" });
        outline.Children.Add(paragraph);
        page.Outlines.Add(outline);

        OfficeDrawing drawing = page.ToDrawing();
        OfficeDrawingText[] text = drawing.Elements.OfType<OfficeDrawingText>().ToArray();
        string combined = string.Concat(text.Select(item => item.Text));
        OfficeDrawingText next = Assert.Single(text, item => item.Text == "Next");

        Assert.Contains("•", combined, StringComparison.Ordinal);
        Assert.Contains("☐", combined, StringComparison.Ordinal);
        Assert.True(next.X > 0.25D * OneNotePageRenderer.PointsPerHalfInch + 18D);
        Assert.True(next.Y > 1D * OneNotePageRenderer.PointsPerHalfInch);
    }

    [Fact]
    public void EmptyTaggedListParagraphRendersItsSyntheticPrefix() {
        var page = new OneNotePage { PageSize = OneNotePageSize.IndexCard };
        var paragraph = new OneNoteParagraph {
            List = new OneNoteListInfo { Ordered = false }
        };
        paragraph.Tags.Add(new OneNoteTag { IsCheckable = true, IsCompleted = false });
        page.DirectContent.Add(paragraph);

        OfficeDrawingRichText text = Assert.Single(page.ToDrawing().Elements.OfType<OfficeDrawingRichText>());
        string rendered = string.Concat(text.Runs.Select(run => run.Text));

        Assert.Contains("•", rendered, StringComparison.Ordinal);
        Assert.Contains("☐", rendered, StringComparison.Ordinal);
    }

    [Fact]
    public void OversizedInlineMathRendersReadableFallbackInsideItsOutline() {
        const string expressionText = "MMMMMMMMMMMMMMMMMMMMMMMM";
        var page = new OneNotePage { PageSize = OneNotePageSize.IndexCard };
        var outline = new OneNoteOutline { Layout = new OneNoteLayout { XHalfInches = 0.25D, YHalfInches = 0.5D, WidthHalfInches = 0.75D } };
        var paragraph = new OneNoteParagraph();
        paragraph.AddMath(OfficeMath.Identifier(expressionText));
        outline.Children.Add(paragraph);
        page.Outlines.Add(outline);

        OneNotePageVisualSnapshot snapshot = OneNotePageRenderer.CreateSnapshot(page);
        OfficeDrawingText fallback = Assert.Single(snapshot.Drawing.Elements.OfType<OfficeDrawingText>(), item => item.Text == expressionText);
        double outlineRight = (0.25D + 0.75D) * OneNotePageRenderer.PointsPerHalfInch;

        Assert.True(fallback.X + fallback.Width <= outlineRight + 0.001D);
        Assert.Contains(snapshot.Diagnostics, diagnostic => diagnostic.Code == "ONENOTE_RENDER_MATH_CLIPPED");
    }

    [Fact]
    public void AutomaticCanvasIncludesPositionedOutlineChildren() {
        var page = new OneNotePage { PageSize = OneNotePageSize.Automatic, WidthHalfInches = 1D, HeightHalfInches = 1D };
        var outline = new OneNoteOutline { Layout = new OneNoteLayout { XHalfInches = 0D, YHalfInches = 0D, WidthHalfInches = 2D } };
        var paragraph = new OneNoteParagraph { Layout = new OneNoteLayout { XHalfInches = 8D, YHalfInches = 10D, WidthHalfInches = 2D } };
        paragraph.Runs.Add(new OneNoteTextRun { Text = "Positioned child" });
        outline.Children.Add(paragraph);
        page.Outlines.Add(outline);
        var options = new OneNotePageRenderingOptions {
            AutomaticPageWidth = OfficeLength.Points(120D),
            AutomaticPageHeight = OfficeLength.Points(120D),
            AutomaticPagePadding = OfficeLength.Points(24D),
            Content = OneNotePageContent.All & ~OneNotePageContent.Title
        };

        OfficeDrawing drawing = page.ToDrawing(options);
        OfficeDrawingRichText text = Assert.Single(drawing.Elements.OfType<OfficeDrawingRichText>());

        Assert.True(text.X + text.Width + options.AutomaticPagePadding.ToPoints() <= drawing.Width + 0.001D);
        Assert.True(text.Y + text.Height + options.AutomaticPagePadding.ToPoints() <= drawing.Height + 0.001D);
    }

    [Fact]
    public void AutomaticCanvasIncludesPositionedParagraphChildren() {
        var page = new OneNotePage { PageSize = OneNotePageSize.Automatic, WidthHalfInches = 1D, HeightHalfInches = 1D };
        var parent = new OneNoteParagraph { Layout = new OneNoteLayout { WidthHalfInches = 2D } };
        parent.Runs.Add(new OneNoteTextRun { Text = "Parent" });
        var positioned = new OneNoteParagraph { Layout = new OneNoteLayout { XHalfInches = 8D, YHalfInches = 1D, WidthHalfInches = 2D } };
        positioned.Runs.Add(new OneNoteTextRun { Text = "Positioned nested child" });
        parent.Children.Add(positioned);
        page.DirectContent.Add(parent);
        var options = new OneNotePageRenderingOptions {
            AutomaticPageWidth = OfficeLength.Points(120D),
            AutomaticPageHeight = OfficeLength.Points(120D),
            AutomaticPagePadding = OfficeLength.Points(24D),
            Content = OneNotePageContent.All & ~OneNotePageContent.Title
        };

        OfficeDrawing drawing = page.ToDrawing(options);
        OfficeDrawingRichText text = Assert.Single(
            drawing.Elements.OfType<OfficeDrawingRichText>(),
            item => item.Runs.Any(run => run.Text == "Positioned nested child"));

        Assert.True(text.X + text.Width + options.AutomaticPagePadding.ToPoints() <= drawing.Width + 0.001D);
        Assert.True(text.Y + text.Height + options.AutomaticPagePadding.ToPoints() <= drawing.Height + 0.001D);
    }

    [Fact]
    public void PositionedElementAtCanvasEdgeUsesTheActualRemainingWidth() {
        var page = new OneNotePage {
            PageSize = OneNotePageSize.Custom,
            WidthHalfInches = 4D,
            HeightHalfInches = 4D
        };
        var paragraph = new OneNoteParagraph {
            Layout = new OneNoteLayout { XHalfInches = 3.99D, YHalfInches = 0.5D, WidthHalfInches = 1D }
        };
        paragraph.Runs.Add(new OneNoteTextRun { Text = "edge" });
        page.DirectContent.Add(paragraph);

        OfficeDrawing drawing = page.ToDrawing(new OneNotePageRenderingOptions { Content = OneNotePageContent.All & ~OneNotePageContent.Title });
        OfficeDrawingRichText text = Assert.Single(drawing.Elements.OfType<OfficeDrawingRichText>());

        Assert.True(text.Width > 0D);
        Assert.True(text.X + text.Width <= drawing.Width + 0.001D);
    }

    [Fact]
    public void NegativeElementOffsetClipsInkInsteadOfShiftingItOntoThePage() {
        var page = new OneNotePage {
            PageSize = OneNotePageSize.Custom,
            WidthHalfInches = 4D,
            HeightHalfInches = 3D
        };
        var ink = new OneNoteInk {
            Layout = new OneNoteLayout { XHalfInches = -1D, YHalfInches = 1D, WidthHalfInches = 2D, HeightHalfInches = 1D }
        };
        ink.Ink.Add(new OfficeInkStroke { Width = 0.1D, Height = 0.1D }
            .AddPoint(0D, 0.5D)
            .AddPoint(2D, 0.5D));
        page.DirectContent.Add(ink);

        OfficeDrawing drawing = page.ToDrawing(new OneNotePageRenderingOptions { Content = OneNotePageContent.All & ~OneNotePageContent.Title });
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(drawing, 1D, OfficeColor.White);

        Assert.Contains(Enumerable.Range(0, raster.Height), y => raster.GetPixel(20, y) != OfficeColor.White);
        Assert.DoesNotContain(Enumerable.Range(0, raster.Height), y => raster.GetPixel(60, y) != OfficeColor.White);
    }

    [Fact]
    public void NegativeVerticalElementOffsetClipsInkInsteadOfShiftingItOntoThePage() {
        var page = new OneNotePage {
            PageSize = OneNotePageSize.Custom,
            WidthHalfInches = 3D,
            HeightHalfInches = 4D
        };
        var ink = new OneNoteInk {
            Layout = new OneNoteLayout { XHalfInches = 1D, YHalfInches = -1D, WidthHalfInches = 1D, HeightHalfInches = 2D }
        };
        ink.Ink.Add(new OfficeInkStroke { Width = 0.1D, Height = 0.1D }
            .AddPoint(0.5D, 0D)
            .AddPoint(0.5D, 2D));
        page.DirectContent.Add(ink);

        OfficeDrawing drawing = page.ToDrawing(new OneNotePageRenderingOptions { Content = OneNotePageContent.All & ~OneNotePageContent.Title });
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(drawing, 1D, OfficeColor.White);

        Assert.Contains(Enumerable.Range(0, raster.Width), x => raster.GetPixel(x, 20) != OfficeColor.White);
        Assert.DoesNotContain(Enumerable.Range(0, raster.Width), x => raster.GetPixel(x, 60) != OfficeColor.White);
    }

    [Fact]
    public void ClippedOrderedParagraphAdvancesFollowingListNumbering() {
        var page = new OneNotePage { PageSize = OneNotePageSize.IndexCard };
        var clipped = new OneNoteParagraph {
            Layout = new OneNoteLayout { YHalfInches = -0.1D },
            List = new OneNoteListInfo { Ordered = true, Level = 1, Restart = true, DisplayIndex = 1 }
        };
        clipped.Runs.Add(new OneNoteTextRun { Text = "Clipped" });
        var following = new OneNoteParagraph {
            List = new OneNoteListInfo { Ordered = true, Level = 1 }
        };
        following.Runs.Add(new OneNoteTextRun { Text = "Following" });
        page.DirectContent.Add(clipped);
        page.DirectContent.Add(following);

        OfficeDrawing drawing = page.ToDrawing(new OneNotePageRenderingOptions { Content = OneNotePageContent.All & ~OneNotePageContent.Title });
        OfficeDrawingRichText followingText = Assert.Single(
            drawing.Elements.OfType<OfficeDrawingRichText>(),
            item => item.Runs.Any(run => run.Text.Contains("Following", StringComparison.Ordinal)));

        Assert.StartsWith("2. ", followingText.Runs[0].Text, StringComparison.Ordinal);
    }

    [Fact]
    public void ParagraphChildrenRenderAfterRunsAndExplicitFlowHeightIsReserved() {
        var page = new OneNotePage { PageSize = OneNotePageSize.IndexCard };
        var outline = new OneNoteOutline { Layout = new OneNoteLayout { XHalfInches = 0.25D, YHalfInches = 0.5D, WidthHalfInches = 4D } };
        var parent = new OneNoteParagraph { Layout = new OneNoteLayout { HeightHalfInches = 2D } };
        parent.Runs.Add(new OneNoteTextRun { Text = "Parent" });
        var nested = new OneNoteParagraph();
        nested.Runs.Add(new OneNoteTextRun { Text = "Nested" });
        parent.Children.Add(nested);
        var following = new OneNoteParagraph();
        following.Runs.Add(new OneNoteTextRun { Text = "Following" });
        outline.Children.Add(parent);
        outline.Children.Add(following);
        page.Outlines.Add(outline);

        OfficeDrawingRichText[] text = page.ToDrawing().Elements.OfType<OfficeDrawingRichText>().ToArray();
        OfficeDrawingRichText parentText = Assert.Single(text, item => item.Runs.Any(run => run.Text == "Parent"));
        OfficeDrawingRichText nestedText = Assert.Single(text, item => item.Runs.Any(run => run.Text == "Nested"));
        OfficeDrawingRichText followingText = Assert.Single(text, item => item.Runs.Any(run => run.Text == "Following"));

        Assert.True(nestedText.Y >= parentText.Y + parentText.Height);
        Assert.True(followingText.Y >= parentText.Y + 2D * OneNotePageRenderer.PointsPerHalfInch);
    }

    [Fact]
    public void TopLevelOutlineHeightReservesFollowingFlowContent() {
        var page = new OneNotePage { PageSize = OneNotePageSize.IndexCard };
        var first = new OneNoteOutline { Layout = new OneNoteLayout { HeightHalfInches = 2D } };
        var firstParagraph = new OneNoteParagraph();
        firstParagraph.Runs.Add(new OneNoteTextRun { Text = "First" });
        first.Children.Add(firstParagraph);
        var second = new OneNoteOutline();
        var secondParagraph = new OneNoteParagraph();
        secondParagraph.Runs.Add(new OneNoteTextRun { Text = "Second" });
        second.Children.Add(secondParagraph);
        page.Outlines.Add(first);
        page.Outlines.Add(second);

        OfficeDrawingRichText[] text = page.ToDrawing().Elements.OfType<OfficeDrawingRichText>().ToArray();
        OfficeDrawingRichText firstText = Assert.Single(text, item => item.Runs.Any(run => run.Text == "First"));
        OfficeDrawingRichText secondText = Assert.Single(text, item => item.Runs.Any(run => run.Text == "Second"));

        Assert.True(secondText.Y >= firstText.Y + 2D * OneNotePageRenderer.PointsPerHalfInch);
    }

    [Fact]
    public void PageAndElementRightToLeftDefaultsAlignBodyParagraphsToTheRight() {
        var page = new OneNotePage { PageSize = OneNotePageSize.IndexCard, RightToLeft = true };
        var outline = new OneNoteOutline { Layout = new OneNoteLayout { XHalfInches = 0.25, YHalfInches = 1, WidthHalfInches = 4.5 } };
        var paragraph = new OneNoteParagraph();
        paragraph.Runs.Add(new OneNoteTextRun { Text = "مرحبا" });
        outline.Children.Add(paragraph);
        page.Outlines.Add(outline);

        OfficeDrawing drawing = page.ToDrawing();
        OfficeDrawingRichText body = Assert.Single(drawing.Elements.OfType<OfficeDrawingRichText>());

        Assert.Equal(OfficeTextAlignment.Right, body.Alignment);
    }

    [Fact]
    public void ParagraphSpacingCollapsesAndExactLineSpacingFlowsToTheNextParagraph() {
        var page = new OneNotePage { PageSize = OneNotePageSize.IndexCard };
        var outline = new OneNoteOutline { Layout = new OneNoteLayout { XHalfInches = 0.25, YHalfInches = 0.5, WidthHalfInches = 4.5 } };
        var first = new OneNoteParagraph();
        first.Style.ExactLineSpacingHalfInches = 0.75D;
        first.Style.SpaceAfterHalfInches = 0.5D;
        first.Runs.Add(new OneNoteTextRun { Text = "First line\nSecond line" });
        var second = new OneNoteParagraph();
        second.Style.SpaceBeforeHalfInches = 1D;
        second.Runs.Add(new OneNoteTextRun { Text = "Next paragraph" });
        outline.Children.Add(first);
        outline.Children.Add(second);
        page.Outlines.Add(outline);

        OfficeDrawingRichText[] text = page.ToDrawing().Elements.OfType<OfficeDrawingRichText>().ToArray();

        Assert.Equal(2, text.Length);
        Assert.Equal(27D, text[0].LineHeight!.Value, 6);
        Assert.Equal(36D, text[1].Y - (text[0].Y + text[0].Height), 6);
    }

    [Fact]
    public void RichTextHeightWrapsEachHardLineIndependently() {
        var page = new OneNotePage { PageSize = OneNotePageSize.IndexCard };
        var outline = new OneNoteOutline { Layout = new OneNoteLayout { XHalfInches = 0.25, YHalfInches = 0.5, WidthHalfInches = 4 } };
        var paragraph = new OneNoteParagraph();
        string wideLine = new string('M', 30);
        paragraph.Runs.Add(new OneNoteTextRun { Text = wideLine + "\n" + wideLine });
        outline.Children.Add(paragraph);
        page.Outlines.Add(outline);

        OfficeDrawingRichText text = Assert.Single(page.ToDrawing().Elements.OfType<OfficeDrawingRichText>());

        Assert.True(text.Height >= text.LineHeight!.Value * 4D);
    }

    [Fact]
    public void NarrowTableRowsMeasureWrappedCellContentAndAlwaysUseHalfInchColumnWidths() {
        var page = new OneNotePage { PageSize = OneNotePageSize.Letter };
        var table = new OneNoteTable { Layout = new OneNoteLayout { XHalfInches = 0.5, YHalfInches = 0.5, WidthHalfInches = 5 }, BordersVisible = true };
        table.ColumnWidthsHalfInches.Add(50D);
        table.ColumnWidthsHalfInches.Add(50D);
        var firstRow = new OneNoteTableRow();
        firstRow.Cells.Add(CellWithText(string.Join(" ", Enumerable.Repeat("wrapped", 20))));
        firstRow.Cells.Add(CellWithText("side"));
        var secondRow = new OneNoteTableRow();
        secondRow.Cells.Add(CellWithText("next"));
        secondRow.Cells.Add(CellWithText("row"));
        table.Rows.Add(firstRow);
        table.Rows.Add(secondRow);
        page.DirectContent.Add(table);

        OfficeDrawingShape[] frames = page.ToDrawing().Elements.OfType<OfficeDrawingShape>()
            .Where(shape => shape.Shape.StrokeWidth == 0.75D)
            .ToArray();

        Assert.Equal(4, frames.Length);
        Assert.True(frames[0].Shape.Height > 32D);
        Assert.Equal(90D, frames[1].X - frames[0].X, 6);
        Assert.True(frames[2].Y >= frames[0].Y + frames[0].Shape.Height);
    }

    [Fact]
    public void TableMeasurementDoesNotAdvanceOrderedListNumbering() {
        var page = new OneNotePage { PageSize = OneNotePageSize.Letter };
        var table = new OneNoteTable { Layout = new OneNoteLayout { XHalfInches = 0.5D, YHalfInches = 0.5D, WidthHalfInches = 4D } };
        table.ColumnWidthsHalfInches.Add(4D);
        var row = new OneNoteTableRow();
        var cell = new OneNoteTableCell();
        var first = new OneNoteParagraph {
            List = new OneNoteListInfo { Ordered = true, Level = 1, Restart = true, DisplayIndex = 1 }
        };
        first.Runs.Add(new OneNoteTextRun { Text = "First" });
        var second = new OneNoteParagraph {
            List = new OneNoteListInfo { Ordered = true, Level = 1 }
        };
        second.Runs.Add(new OneNoteTextRun { Text = "Second" });
        cell.Content.Add(first);
        cell.Content.Add(second);
        row.Cells.Add(cell);
        table.Rows.Add(row);
        page.DirectContent.Add(table);

        OfficeDrawingRichText[] paragraphs = page.ToDrawing(new OneNotePageRenderingOptions { Content = OneNotePageContent.All & ~OneNotePageContent.Title })
            .Elements.OfType<OfficeDrawingRichText>().ToArray();

        Assert.Equal(2, paragraphs.Length);
        Assert.StartsWith("1. ", paragraphs[0].Runs[0].Text, StringComparison.Ordinal);
        Assert.StartsWith("2. ", paragraphs[1].Runs[0].Text, StringComparison.Ordinal);
    }

    [Fact]
    public void TableCellChildrenHonorPositionAndWidthLayouts() {
        var page = new OneNotePage { PageSize = OneNotePageSize.Letter };
        var table = new OneNoteTable { Layout = new OneNoteLayout { XHalfInches = 0.5D, YHalfInches = 0.5D, WidthHalfInches = 4D }, BordersVisible = true };
        table.ColumnWidthsHalfInches.Add(4D);
        var row = new OneNoteTableRow();
        var cell = new OneNoteTableCell();
        var positioned = new OneNoteParagraph { Layout = new OneNoteLayout { XHalfInches = 0.5D, YHalfInches = 0.25D, WidthHalfInches = 1D } };
        positioned.Runs.Add(new OneNoteTextRun { Text = "Positioned cell child" });
        cell.Content.Add(positioned);
        row.Cells.Add(cell);
        table.Rows.Add(row);
        page.DirectContent.Add(table);

        OfficeDrawing drawing = page.ToDrawing(new OneNotePageRenderingOptions { Content = OneNotePageContent.All & ~OneNotePageContent.Title });
        OfficeDrawingShape frame = Assert.Single(
            drawing.Elements.OfType<OfficeDrawingShape>(),
            shape => shape.Shape.StrokeWidth == 0.75D);
        OfficeDrawingRichText text = Assert.Single(drawing.Elements.OfType<OfficeDrawingRichText>());

        Assert.Equal(frame.X + 4D + 0.5D * OneNotePageRenderer.PointsPerHalfInch, text.X, 6);
        Assert.Equal(frame.Y + 4D + 0.25D * OneNotePageRenderer.PointsPerHalfInch, text.Y, 6);
        Assert.Equal(OneNotePageRenderer.PointsPerHalfInch, text.Width, 6);
    }

    [Fact]
    public void AutomaticCanvasExpandsForSoftWrappedParagraphsAndMeasuredTables() {
        var page = new OneNotePage { PageSize = OneNotePageSize.Automatic };
        var paragraph = new OneNoteParagraph();
        paragraph.Runs.Add(new OneNoteTextRun { Text = string.Join(" ", Enumerable.Repeat("automatic wrapping", 600)) });
        page.DirectContent.Add(paragraph);

        OfficeDrawing drawing = page.ToDrawing(new OneNotePageRenderingOptions {
            AutomaticPageWidth = OfficeLength.Points(240D),
            AutomaticPageHeight = OfficeLength.Points(120D),
            AutomaticPagePadding = OfficeLength.Points(24D),
            Content = OneNotePageContent.All & ~OneNotePageContent.Title
        });
        OfficeDrawingRichText text = Assert.Single(drawing.Elements.OfType<OfficeDrawingRichText>());

        Assert.True(drawing.Height > 792D);
        Assert.True(text.Y + text.Height + 24D <= drawing.Height + 0.001D);
    }

    [Fact]
    public void AutomaticCanvasUsesIntrinsicHeightForTallImagesWithoutStoredDimensions() {
        var page = new OneNotePage { PageSize = OneNotePageSize.Automatic };
        page.DirectContent.Add(new OneNoteImage {
            FileName = "tall.png",
            MediaType = "image/png",
            Payload = OneNoteBinaryPayload.FromBytes(OfficePngWriter.Encode(
                new OfficeRasterImage(10, 1600, OfficeColor.CornflowerBlue)))
        });
        var options = new OneNotePageRenderingOptions {
            AutomaticPageWidth = OfficeLength.Points(180D),
            AutomaticPageHeight = OfficeLength.Points(120D),
            AutomaticPagePadding = OfficeLength.Points(24D),
            Content = OneNotePageContent.All & ~OneNotePageContent.Title
        };

        OfficeDrawing drawing = page.ToDrawing(options);
        OfficeDrawingImage image = Assert.Single(drawing.Elements.OfType<OfficeDrawingImage>());

        Assert.InRange(image.Projection.Height, 1199D, 1201D);
        Assert.True(image.Projection.Y + image.Projection.Height + options.AutomaticPagePadding.ToPoints() <= drawing.Height + 0.001D);
    }

    [Fact]
    public void AutomaticCanvasCapsUntrustedImageLayoutDimensions() {
        var page = new OneNotePage { PageSize = OneNotePageSize.Automatic };
        page.DirectContent.Add(new OneNoteImage {
            FileName = "oversized.png",
            Layout = new OneNoteLayout { WidthHalfInches = double.MaxValue, HeightHalfInches = double.MaxValue },
            Payload = OneNoteBinaryPayload.FromBytes(OfficePngWriter.Encode(
                new OfficeRasterImage(1, 1, OfficeColor.CornflowerBlue)))
        });
        var options = new OneNotePageRenderingOptions {
            Content = OneNotePageContent.All & ~OneNotePageContent.Title,
            MaxImageDimension = OfficeLength.Points(100D),
            AutomaticPagePadding = OfficeLength.Points(10D)
        };

        OfficeDrawing drawing = page.ToDrawing(options);
        OfficeDrawingImage image = Assert.Single(drawing.Elements.OfType<OfficeDrawingImage>());

        Assert.InRange(image.Projection.Width, 1D, 100D);
        Assert.InRange(image.Projection.Height, 1D, 100D);
        Assert.InRange(drawing.Width, 1D, 800D);
        Assert.InRange(drawing.Height, 1D, 800D);
    }

    [Fact]
    public void AutomaticCanvasCapsUntrustedImageDimensionsInsideOutlines() {
        var page = new OneNotePage { PageSize = OneNotePageSize.Automatic };
        var outline = new OneNoteOutline {
            Layout = new OneNoteLayout { WidthHalfInches = 2D }
        };
        outline.Children.Add(new OneNoteImage {
            FileName = "nested-oversized.png",
            Layout = new OneNoteLayout { WidthHalfInches = double.MaxValue, HeightHalfInches = double.MaxValue },
            Payload = OneNoteBinaryPayload.FromBytes(OfficePngWriter.Encode(
                new OfficeRasterImage(1, 1, OfficeColor.CornflowerBlue)))
        });
        page.Outlines.Add(outline);
        var options = new OneNotePageRenderingOptions {
            Content = OneNotePageContent.All & ~OneNotePageContent.Title,
            MaxImageDimension = OfficeLength.Points(100D),
            AutomaticPagePadding = OfficeLength.Points(10D)
        };

        OfficeDrawing drawing = page.ToDrawing(options);
        OfficeDrawingImage image = Assert.Single(drawing.Elements.OfType<OfficeDrawingImage>());

        Assert.InRange(image.Projection.Width, 1D, 100D);
        Assert.InRange(image.Projection.Height, 1D, 100D);
        Assert.InRange(drawing.Width, 1D, 800D);
        Assert.InRange(drawing.Height, 1D, 800D);
    }

    [Fact]
    public void AutomaticCanvasCapsUntrustedImageDimensionsInsideParagraphs() {
        var page = new OneNotePage { PageSize = OneNotePageSize.Automatic };
        var paragraph = new OneNoteParagraph();
        paragraph.Children.Add(new OneNoteImage {
            FileName = "paragraph-oversized.png",
            Layout = new OneNoteLayout {
                WidthHalfInches = double.MaxValue,
                HeightHalfInches = double.MaxValue
            },
            Payload = OneNoteBinaryPayload.FromBytes(OfficePngWriter.Encode(
                new OfficeRasterImage(1, 1, OfficeColor.CornflowerBlue)))
        });
        page.DirectContent.Add(paragraph);
        var options = new OneNotePageRenderingOptions {
            Content = OneNotePageContent.All & ~OneNotePageContent.Title,
            MaxImageDimension = OfficeLength.Points(100D),
            AutomaticPagePadding = OfficeLength.Points(10D)
        };

        OfficeDrawing drawing = page.ToDrawing(options);
        OfficeDrawingImage image = Assert.Single(drawing.Elements
            .OfType<OfficeDrawingImage>());

        Assert.InRange(image.Projection.Width, 1D, 100D);
        Assert.InRange(image.Projection.Height, 1D, 100D);
        Assert.InRange(drawing.Width, 1D, 800D);
        Assert.InRange(drawing.Height, 1D, 800D);
    }

    [Fact]
    public void AutomaticCanvasDoesNotRematerializeImagesBetweenMeasurementPasses() {
        byte[] payload = OfficePngWriter.Encode(new OfficeRasterImage(10, 1600, OfficeColor.CornflowerBlue));
        int opens = 0;
        var page = new OneNotePage { PageSize = OneNotePageSize.Automatic };
        page.DirectContent.Add(new OneNoteImage {
            FileName = "lazy-tall.png",
            Payload = OneNoteBinaryPayload.FromStreamFactory(() => {
                opens++;
                return new MemoryStream(payload, writable: false);
            }, payload.Length)
        });

        OfficeDrawing drawing = page.ToDrawing(new OneNotePageRenderingOptions { Content = OneNotePageContent.All & ~OneNotePageContent.Title });

        Assert.Equal(2, opens);
        Assert.Single(drawing.Elements.OfType<OfficeDrawingImage>());
    }

    [Fact]
    public void ExcludedImagesDoNotOpenLazyPayloadsDuringAutomaticMeasurement() {
        int opens = 0;
        var page = new OneNotePage { PageSize = OneNotePageSize.Automatic };
        page.DirectContent.Add(new OneNoteImage {
            FileName = "excluded.png",
            Payload = OneNoteBinaryPayload.FromStreamFactory(() => {
                opens++;
                return new MemoryStream(new byte[] { 1 }, writable: false);
            }, 1)
        });

        OfficeDrawing drawing = page.ToDrawing(new OneNotePageRenderingOptions { Content = OneNotePageContent.All & ~(OneNotePageContent.Images | OneNotePageContent.Title) });

        Assert.Equal(0, opens);
        Assert.Empty(drawing.Elements.OfType<OfficeDrawingImage>());
    }

    private static OneNoteTableCell CellWithText(string text) {
        var cell = new OneNoteTableCell();
        var paragraph = new OneNoteParagraph();
        paragraph.Runs.Add(new OneNoteTextRun { Text = text });
        cell.Content.Add(paragraph);
        return cell;
    }

    private static OneNotePage CreateVisualPage(string title = "Premium canvas") {
        var page = new OneNotePage { Title = title, PageSize = OneNotePageSize.IndexCard };
        var outline = new OneNoteOutline { Layout = new OneNoteLayout { XHalfInches = 0.35, YHalfInches = 1.25, WidthHalfInches = 5.3 } };
        var paragraph = new OneNoteParagraph();
        paragraph.Runs.Add(new OneNoteTextRun { Text = "Rich " });
        var bold = new OneNoteTextRun { Text = "OneNote" };
        bold.Style.Bold = true;
        bold.Style.ColorArgb = 0xFF2255AA;
        paragraph.Runs.Add(bold);
        paragraph.Runs.Add(new OneNoteTextRun { Text = " canvas with " });
        paragraph.AddMath(OfficeMath.Fraction(OfficeMath.Number("1"), OfficeMath.Number("2")));
        outline.Children.Add(paragraph);

        var image = new OneNoteImage {
            FileName = "blue.png",
            MediaType = "image/png",
            AltText = "Blue sample",
            WidthHalfInches = 1.2,
            HeightHalfInches = 0.6,
            Payload = OneNoteBinaryPayload.FromBytes(OfficePngWriter.Encode(new OfficeRasterImage(8, 4, OfficeColor.CornflowerBlue)))
        };
        outline.Children.Add(image);

        var table = new OneNoteTable { BordersVisible = true };
        table.ColumnWidthsHalfInches.Add(2.4);
        table.ColumnWidthsHalfInches.Add(2.4);
        var row = new OneNoteTableRow();
        var left = new OneNoteTableCell { ShadingColorArgb = 0xFFF1F5FA };
        var leftParagraph = new OneNoteParagraph();
        leftParagraph.Runs.Add(new OneNoteTextRun { Text = "Ink" });
        left.Content.Add(leftParagraph);
        var right = new OneNoteTableCell();
        var rightParagraph = new OneNoteParagraph();
        rightParagraph.Runs.Add(new OneNoteTextRun { Text = "Math" });
        right.Content.Add(rightParagraph);
        row.Cells.Add(left);
        row.Cells.Add(right);
        table.Rows.Add(row);
        outline.Children.Add(table);

        var ink = new OneNoteInk();
        var stroke = new OfficeInkStroke {
            Color = OfficeColor.Crimson,
            Width = 0.04,
            Height = 0.04,
            FitToCurve = true
        };
        stroke.AddPoint(0.2, 0.1, 0.4).AddPoint(1.2, 0.45, 1D).AddPoint(2.2, 0.15, 0.6);
        ink.Ink.Add(stroke);
        outline.Children.Add(ink);
        outline.Children.Add(new OneNoteEmbeddedFile { FileName = "brief.pdf", MediaType = "application/pdf", Payload = OneNoteBinaryPayload.FromBytes(new byte[] { 1, 2, 3 }) });
        page.Outlines.Add(outline);
        return page;
    }
}
