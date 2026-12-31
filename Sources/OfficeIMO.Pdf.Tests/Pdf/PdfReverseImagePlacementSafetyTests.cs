using OfficeIMO.Rtf.Pdf;
using OfficeIMO.Pdf.Word;
using OfficeIMO.Pdf.Excel;
using OfficeIMO.Pdf.PowerPoint;
using OfficeIMO.Html.Pdf;
using OfficeIMO.Excel.Pdf;
using OfficeIMO.Pdf;
using OfficeIMO.PowerPoint.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfReverseImagePlacementSafetyTests {
    private static readonly byte[] Png = PdfPngTestImages.CreateRgbPng(8, 4);

    [Fact]
    public void InvisibleImagePlacementsAreSuppressedAcrossEditableAdapters() {
        byte[] source = CreateDocument()
            .Canvas(canvas => canvas.Effect(
                OfficeIMO.Drawing.OfficeTransform.Identity,
                0D,
                effect => effect.Image(Png, global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(30D), global::OfficeIMO.OfficeLength.Points(80D), global::OfficeIMO.OfficeLength.Points(40D))))
            .ToBytes();
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(source);
        Assert.Equal(0D, Assert.Single(Assert.Single(logical.Pages).Images).Placements[0].EffectiveOpacity);

        PdfWordConversionResult word = logical.ConvertToWordWithEvidence();
        using (word.Value) {
            Assert.Empty(word.Value.Images);
            Assert.Contains(word.Report.Warnings, static warning =>
                warning.Code == "pdf-invisible-image-placement-suppressed" &&
                warning.LossKind == OfficeConversionLossKind.None);
        }

        PdfHtmlConversionResult html = logical.ToHtmlResult(new PdfHtmlExportOptions());
        Assert.DoesNotContain("data:image/", html.Value, StringComparison.Ordinal);
        Assert.Contains(html.Report.Warnings, static warning =>
            warning.Code == OfficeDiagnosticCodes.InvisibleImagePlacementSuppressed &&
            warning.LossKind == OfficeConversionLossKind.None);

        PdfPowerPointConversionResult powerPoint = logical.ConvertToPowerPointWithEvidence(
            PdfPowerPointExportOptions.CreateEditableContent());
        using (powerPoint.Value) {
            Assert.Empty(powerPoint.Value.Slides.SelectMany(static slide => slide.Images));
            Assert.Equal(0, Assert.Single(powerPoint.Report.EditablePages).OmittedImageCount);
            Assert.Contains(powerPoint.Report.Warnings, static warning =>
                warning.Code == "pdf-invisible-image-placement-suppressed" &&
                warning.LossKind == OfficeConversionLossKind.None);
        }
    }

    [Fact]
    public void InvisibleImagesDoNotCreateOmissionLossWhenImageOutputIsDisabled() {
        byte[] invisible = CreateDocument()
            .Canvas(canvas => canvas.Effect(
                OfficeIMO.Drawing.OfficeTransform.Identity,
                0D,
                effect => effect.Image(Png, global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(30D), global::OfficeIMO.OfficeLength.Points(80D), global::OfficeIMO.OfficeLength.Points(40D))))
            .ToBytes();
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(invisible);
        Assert.Single(Assert.Single(logical.Pages).Images);
        PdfHtmlConversionResult html = logical.ToHtmlResult(new PdfHtmlExportOptions {
            Profile = PdfHtmlProfile.Semantic,
            ImageExportMode = OfficeImageExportMode.None
        });

        Assert.False(html.HasLoss);
        Assert.DoesNotContain(html.Report.Warnings, static warning =>
            warning.Code is OfficeDiagnosticCodes.PdfImagesOmitted or OfficeDiagnosticCodes.PdfSemanticLayoutReflowed);

        PdfWordConversionResult word = logical.ConvertToWordWithEvidence(new PdfWordExportOptions {
            ImageImport = PdfWordImageImport.None
        });
        using (word.Value) {
            Assert.False(word.HasLoss);
            Assert.Contains(word.Value.Paragraphs, static paragraph =>
                paragraph.Text == "No supported PDF content detected.");
            Assert.DoesNotContain(word.Report.Warnings, static warning =>
                warning.Code is "pdf-image-skipped" or "pdf-editable-layout-reconstructed");
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SuppressedImageOnlyPageDoesNotCreateAnEmptyWordPage(bool preserveSourcePageSize) {
        byte[] source = CreateDocument()
            .Paragraph(paragraph => paragraph.AddText("Visible first page"))
            .PageBreak()
            .Canvas(canvas => canvas.Effect(
                OfficeIMO.Drawing.OfficeTransform.Identity,
                0D,
                effect => effect.Image(Png, global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(30D), global::OfficeIMO.OfficeLength.Points(80D), global::OfficeIMO.OfficeLength.Points(40D))))
            .ToBytes();
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(source);

        PdfWordConversionResult word = logical.ConvertToWordWithEvidence(new PdfWordExportOptions {
            PreserveSourcePageSize = preserveSourcePageSize,
            IncludeEmptyPages = false
        });
        using (word.Value) {
            Assert.Contains(word.Value.Paragraphs, static paragraph =>
                paragraph.Text.Contains("Visible first page", StringComparison.Ordinal));
            Assert.Empty(word.Value.Images);
            Assert.Empty(word.Value.PageBreaks);
            Assert.Single(word.Value.Sections);
            Assert.Contains(word.Report.Warnings, static warning =>
                warning.Code == "pdf-invisible-image-placement-suppressed" &&
                warning.LossKind == OfficeConversionLossKind.None);
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SuppressedLeadingImageOnlyPageDoesNotCreateAnEmptyWordPage(bool preserveSourcePageSize) {
        byte[] source = CreateDocument()
            .Canvas(canvas => canvas.Effect(
                OfficeIMO.Drawing.OfficeTransform.Identity,
                0D,
                effect => effect.Image(Png, global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(30D), global::OfficeIMO.OfficeLength.Points(80D), global::OfficeIMO.OfficeLength.Points(40D))))
            .PageBreak()
            .Paragraph(paragraph => paragraph.AddText("Visible second page"))
            .ToBytes();
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(source);

        PdfWordConversionResult word = logical.ConvertToWordWithEvidence(new PdfWordExportOptions {
            PreserveSourcePageSize = preserveSourcePageSize,
            IncludeEmptyPages = false
        });
        using (word.Value) {
            Assert.Contains(word.Value.Paragraphs, static paragraph =>
                paragraph.Text.Contains("Visible second page", StringComparison.Ordinal));
            Assert.Empty(word.Value.Images);
            Assert.Empty(word.Value.PageBreaks);
            Assert.Single(word.Value.Sections);
            Assert.Contains(word.Report.Warnings, static warning =>
                warning.Code == "pdf-invisible-image-placement-suppressed" &&
                warning.LossKind == OfficeConversionLossKind.None);
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void RejectedMiddleImageDoesNotCreateAnEmptyWordPage(bool preserveSourcePageSize) {
        byte[] source = CreateThreePageRawJpeg2000Pdf();
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(source);
        Assert.Equal(3, logical.Pages.Count);
        Assert.Single(logical.Pages[1].Images);

        PdfWordConversionResult word = logical.ConvertToWordWithEvidence(new PdfWordExportOptions {
            PreserveSourcePageSize = preserveSourcePageSize,
            IncludeEmptyPages = false
        });
        using (word.Value) {
            Assert.Contains(word.Value.Paragraphs, static paragraph => paragraph.Text.Contains("First page", StringComparison.Ordinal));
            Assert.Contains(word.Value.Paragraphs, static paragraph => paragraph.Text.Contains("Third page", StringComparison.Ordinal));
            Assert.Empty(word.Value.Images);
            Assert.Equal(preserveSourcePageSize ? 2 : 1, word.Value.Sections.Count);
            Assert.Equal(preserveSourcePageSize ? 0 : 1, word.Value.PageBreaks.Count);
            Assert.Contains(word.Report.Warnings, static warning => warning.Code == "pdf-image-embedding-skipped");
        }
    }

    [Fact]
    public void UnplacedImageResourcesAreLossFreeInPositionedHtml() {
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(CreateRawImagePdf(
            "q 40 0 0 20 20 30 cm /Im1 Do Q\n"));
        PdfLogicalPage page = Assert.Single(logical.Pages);
        PdfLogicalImage placedImage = Assert.Single(page.Images);
        var unplacedImage = new PdfLogicalImage(placedImage.SourceImage);
        var builder = new StringBuilder();
        PdfHtmlExportOptions options = PdfHtmlExportOptions.CreatePositionedReviewProfile();

        PdfHtmlConverterExtensions.AppendPositionedImagePlaceholders(
            builder,
            page,
            new[] { unplacedImage },
            options);

        Assert.DoesNotContain("pdf-image-placeholder", builder.ToString(), StringComparison.Ordinal);
        Assert.Equal(0, options.EmittedImagePlaceholderCount);
        Assert.False(options.Report.HasLoss);
        Assert.Contains(options.Report.Warnings, static warning =>
            warning.Code == OfficeDiagnosticCodes.UnplacedImageResourceNotEmbedded &&
            warning.LossKind == OfficeConversionLossKind.None);
    }

    [Theory]
    [InlineData("q 40 0 0 20 200 30 cm /Im1 Do Q\n")]
    [InlineData("q 0 0 10 10 re W n 40 0 0 20 80 80 cm /Im1 Do Q\n")]
    [InlineData("q 0 0 0 20 20 30 cm /Im1 Do Q\n")]
    public void ImagePlacementsWithoutVisiblePageIntersectionAreLossFree(string content) {
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(CreateRawImagePdf(content));
        Assert.Single(Assert.Single(logical.Pages).Images);
        Assert.Equal(0, PdfLogicalTableAnalysis.AnalyzeExtractionScope(logical).ImageCount);

        PdfWordConversionResult word = logical.ConvertToWordWithEvidence();
        using (word.Value) {
            Assert.Empty(word.Value.Images);
            Assert.False(word.HasLoss);
            Assert.Contains(word.Value.Paragraphs, static paragraph =>
                paragraph.Text == "No supported PDF content detected.");
            Assert.Contains(word.Report.Warnings, static warning =>
                warning.Code == "pdf-non-visible-image-placement-suppressed" &&
                warning.LossKind == OfficeConversionLossKind.None);
        }

        PdfHtmlConversionResult html = logical.ToHtmlResult(new PdfHtmlExportOptions());
        Assert.DoesNotContain("data:image/", html.Value, StringComparison.Ordinal);
        Assert.DoesNotContain("<figure class=\"pdf-image-placeholder\"", html.Value, StringComparison.Ordinal);
        Assert.Equal(0, html.Summary.ImagePlaceholderCount);
        Assert.False(html.HasLoss);
        Assert.Contains(html.Report.Warnings, static warning =>
            warning.Code == OfficeDiagnosticCodes.NonVisibleImagePlacementSuppressed &&
            warning.LossKind == OfficeConversionLossKind.None);

        PdfPowerPointConversionResult editable = logical.ConvertToPowerPointWithEvidence(
            PdfPowerPointExportOptions.CreateEditableContent());
        using (editable.Value) {
            Assert.Empty(editable.Value.Slides.SelectMany(static slide => slide.Images));
            Assert.Equal(0, Assert.Single(editable.Report.EditablePages).OmittedImageCount);
            Assert.DoesNotContain(editable.Report.Warnings, static warning =>
                warning.LossKind == OfficeConversionLossKind.Omission);
            Assert.Contains(editable.Report.Warnings, static warning =>
                warning.Code == "pdf-non-visible-image-placement-suppressed" &&
                warning.LossKind == OfficeConversionLossKind.None);
        }

        PdfExcelTableImportResult excel = logical.ConvertToExcelWithEvidence();
        using (excel.Value) {
            Assert.False(excel.HasLoss);
            Assert.Equal(0, excel.Report.SourceScope.ImageCount);
        }

        PdfPowerPointConversionResult tables = logical.ConvertToPowerPointWithEvidence(
            PdfPowerPointExportOptions.CreateEditableTables());
        using (tables.Value) {
            Assert.False(tables.HasLoss);
            Assert.Equal(0, tables.Report!.SourceScope!.ImageCount);
            Assert.DoesNotContain(tables.Report.Warnings, static warning => warning.Code == "pdf-images-not-editable");
        }
    }

    [Fact]
    public void NonVisibleUnsupportedImagePayloadDoesNotBecomePowerPointOmissionLoss() {
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(CreateRawImagePdf(
            "q 40 0 0 20 200 30 cm /Im1 Do Q\n",
            imageMask: true));
        Assert.True(Assert.Single(Assert.Single(logical.Pages).Images).SourceImage.IsImageMask);

        PdfPowerPointConversionResult editable = logical.ConvertToPowerPointWithEvidence(
            PdfPowerPointExportOptions.CreateEditableContent());
        using (editable.Value) {
            Assert.Equal(0, Assert.Single(editable.Report.EditablePages).OmittedImageCount);
            Assert.DoesNotContain(editable.Report.Warnings, static warning =>
                warning.LossKind == OfficeConversionLossKind.Omission);
            Assert.Contains(editable.Report.Warnings, static warning =>
                warning.Code == "pdf-non-visible-image-placement-suppressed" &&
                warning.LossKind == OfficeConversionLossKind.None);
        }
    }

    [Fact]
    public void ClippedImagePlacementsEmbedOnlyVisiblePixelsAcrossEditableAdapters() {
        byte[] source = CreateDocument()
            .Canvas(canvas => canvas.Clip(
                global::OfficeIMO.OfficeLength.Points(40D),
                global::OfficeIMO.OfficeLength.Points(40D),
                global::OfficeIMO.OfficeLength.Points(20D),
                global::OfficeIMO.OfficeLength.Points(20D),
                clipped => clipped.Image(Png, global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(80D), global::OfficeIMO.OfficeLength.Points(60D))))
            .ToBytes();
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(source);
        PdfImagePlacement placement = Assert.Single(Assert.Single(Assert.Single(logical.Pages).Images).Placements);
        Assert.NotNull(placement.Clip);

        // The 8x4 image covers 80x60 pt; the 20x20 pt clip shows two columns and two rows of it.
        PdfWordConversionResult word = logical.ConvertToWordWithEvidence();
        using (word.Value) {
            AssertRasterSize(Assert.Single(word.Value.Images).ToBytes(), 2, 2);
            Assert.DoesNotContain(word.Report.Warnings, static warning =>
                warning.Code == "pdf-image-clip-not-safely-editable");
        }

        PdfHtmlConversionResult html = logical.ToHtmlResult(new PdfHtmlExportOptions());
        AssertRasterSize(ExtractSingleDataUri(html.Value), 2, 2);
        Assert.DoesNotContain(html.Report.Warnings, static warning =>
            warning.Code == OfficeDiagnosticCodes.ImageClipNotSafelyEditable);

        PdfPowerPointConversionResult powerPoint = logical.ConvertToPowerPointWithEvidence(
            PdfPowerPointExportOptions.CreateEditableContent());
        using (powerPoint.Value) {
            Assert.Single(powerPoint.Value.Slides.SelectMany(static slide => slide.Images));
            Assert.DoesNotContain(powerPoint.Report.Warnings, static warning =>
                warning.Code == "pdf-image-clip-not-safely-editable");
        }
    }

    private static void AssertRasterSize(byte[] bytes, int width, int height) {
        Assert.True(global::OfficeIMO.Drawing.OfficeRasterImageDecoder.TryDecode(bytes, out global::OfficeIMO.Drawing.OfficeRasterImage? raster));
        Assert.Equal(width, raster!.Width);
        Assert.Equal(height, raster.Height);
    }

    private static byte[] ExtractSingleDataUri(string html) {
        const string Marker = "data:image/png;base64,";
        int start = html.IndexOf(Marker, StringComparison.Ordinal);
        Assert.True(start >= 0);
        Assert.Equal(-1, html.IndexOf("data:image/", start + Marker.Length, StringComparison.Ordinal));
        start += Marker.Length;
        int end = html.IndexOf('"', start);
        return Convert.FromBase64String(html.Substring(start, end - start));
    }

    [Theory]
    [InlineData("0 40 -80 0 120 30", 40D, 80D, 270D, false)]
    [InlineData("0 40 80 0 40 30", 40D, 80D, 270D, true)]
    [InlineData("30 30 -20 20 60 30", 42.43D, 28.28D, 315D, false)]
    public void RotatedImagesKeepTheirSizeAngleAndMirroringInWord(string matrix, double width, double height, double rotation, bool mirrored) {
        PdfWordConversionResult result = PdfDocumentReadResult.Load(CreateRawImagePdf("q " + matrix + " cm /Im1 Do Q\n")).ConvertToWordWithEvidence();

        using (result.Value) {
            WordImage image = Assert.Single(result.Value.Images);
            Assert.Equal(width, image.Width!.Value.ToPoints(), 1);
            Assert.Equal(height, image.Height!.Value.ToPoints(), 1);
            Assert.Equal(rotation, image.Rotation);
            Assert.Equal(mirrored, image.VerticalFlip);
        }
    }

    [Theory]
    [InlineData("0 40 -80 0 120 30", "40 30 40 40", 0, 1)] // the first row of the image is on the left
    [InlineData("0 40 80 0 40 30", "40 30 40 40", 1, 0)]
    public void ClippedRotatedImageOnlyKeepsItsVisiblePixels(string matrix, string clip, int hiddenTop, int hiddenBottom) {
        // The clip shows one of the two rows.
        byte[] source = CreateRawImagePdf("q " + clip + " re W n " + matrix + " cm /Im1 Do Q\n", imageBytes: new byte[] { 255, 0, 0, 0, 0, 255 }, imageHeight: 2);
        PdfLogicalPage page = Assert.Single(PdfDocumentReadResult.Load(source).Pages);
        PdfLogicalImage image = Assert.Single(page.Images);

        PdfImagePlacementImportAssessment assessment = PdfImagePlacementImportPolicy.Analyze(page, image, Assert.Single(image.Placements), PdfImageRotationSupport.QuarterTurns);

        Assert.True(assessment.CanImport);
        Assert.Equal((0, hiddenTop, 0, hiddenBottom), PdfImagePlacementImportPolicy.GetVisibleCropPixels(1, 2, assessment));
    }

    [Fact]
    public void ImageOnItsSideIsWrittenUprightToRtf() {
        // The first row, red, is on the left of the page.
        byte[] source = CreateRawImagePdf("q 0 40 -80 0 120 30 cm /Im1 Do Q\n", imageBytes: new byte[] { 255, 0, 0, 0, 0, 255 }, imageHeight: 2);

        OfficeIMO.Rtf.RtfDocument rtf = PdfDocument.Load(new MemoryStream(source)).Read().ToRtf(new PdfRtfExportOptions());

        OfficeIMO.Rtf.RtfImage image = Assert.Single(rtf.Paragraphs.SelectMany(static paragraph => paragraph.Inlines).OfType<OfficeIMO.Rtf.RtfImage>());
        Assert.Equal(80D, image.DesiredWidth!.Value.ToPoints());
        Assert.Equal(40D, image.DesiredHeight!.Value.ToPoints());
        OfficeIMO.Drawing.OfficeRasterImage pixels = OfficeIMO.Drawing.OfficeRasterImageDecoder.Decode(image.ToBytes());
        Assert.Equal((2, 1), (pixels.Width, pixels.Height));
        Assert.Equal((255, 255), ((int)pixels.PixelBuffer[0], (int)pixels.PixelBuffer[6]));
    }

    [Fact]
    public void ShearedImagePlacementsAreReportedInsteadOfEmbedded() {
        byte[] source = CreateRawImagePdf("q 80 20 10 40 20 30 cm /Im1 Do Q\n");
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(source);
        PdfLogicalPage page = Assert.Single(logical.Pages);
        PdfImagePlacement placement = Assert.Single(Assert.Single(page.Images).Placements);
        Assert.False(placement.IsAxisAligned);

        AssertRawImageOmittedAcrossEditableAdapters(logical,
            "pdf-image-transform-not-safely-editable", OfficeDiagnosticCodes.ImageTransformNotSafelyEditable);

        PdfHtmlConversionResult positioned = PdfDocument.Load(new System.IO.MemoryStream(source))
            .ToHtmlResult(PdfHtmlExportOptions.CreatePositionedReviewProfile());
        Assert.DoesNotContain("data:image/", positioned.Value, StringComparison.Ordinal);
        Assert.Contains(positioned.Report.Warnings, static warning =>
            warning.Code == OfficeDiagnosticCodes.ImageTransformNotSafelyEditable &&
            warning.LossKind == OfficeConversionLossKind.Omission);
    }

    [Fact]
    public void TextClippedImagePlacementsNeverEmbedRawPixelsAcrossEditableAdapters() {
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(CreateTextClippedRawImagePdf());
        PdfImagePlacement placement = Assert.Single(Assert.Single(Assert.Single(logical.Pages).Images).Placements);
        Assert.NotNull(placement.Clip);
        Assert.True(placement.Clip.ContainsTextClipping);
        Assert.True(placement.Clip.IsRectangle);
        Assert.True(placement.Clip.IsExact);

        AssertRawImageOmittedAcrossEditableAdapters(
            logical,
            "pdf-image-clip-not-safely-editable",
            OfficeDiagnosticCodes.ImageClipNotSafelyEditable);
    }

    [Fact]
    public void PositionedPageAppearanceEmbedsOnlyPixelsVisibleThroughImageClipping() {
        byte[] source = CreateDocument()
            .Canvas(canvas => canvas.Clip(
                global::OfficeIMO.OfficeLength.Points(40D),
                global::OfficeIMO.OfficeLength.Points(40D),
                global::OfficeIMO.OfficeLength.Points(20D),
                global::OfficeIMO.OfficeLength.Points(20D),
                clipped => clipped.Image(Png, global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(80D), global::OfficeIMO.OfficeLength.Points(60D))))
            .ToBytes();

        PdfHtmlConversionResult html = PdfDocument.Load(new System.IO.MemoryStream(source))
            .ToHtmlResult(PdfHtmlExportOptions.CreatePositionedReviewProfile());

        // The page drawing would carry the clipped source pixels, so the page uses positioned images cropped to the clip.
        Assert.DoesNotContain("pdf-page-appearance", html.Value, StringComparison.Ordinal);
        AssertRasterSize(ExtractSingleDataUri(html.Value), 2, 2);
        Assert.Contains(html.Report.Warnings, static warning =>
            warning.Code == OfficeDiagnosticCodes.PageAppearanceUnsafeImageFallback &&
            warning.LossKind == OfficeConversionLossKind.None);
        Assert.DoesNotContain(html.Report.Warnings, static warning =>
            warning.Code == OfficeDiagnosticCodes.ImageClipNotSafelyEditable);
    }

    [Fact]
    public void PositionedPageAppearanceHashesRepeatedBackingImageOnlyOnce() {
        string content = string.Concat(Enumerable.Range(0, 16).Select(index =>
            "q 8 0 0 8 " + (8 + index % 4 * 20).ToString(System.Globalization.CultureInfo.InvariantCulture) + " " +
            (8 + index / 4 * 20).ToString(System.Globalization.CultureInfo.InvariantCulture) + " cm /Im1 Do Q\n"));
        byte[] source = CreateRawImagePdf(content);
        OfficeIMO.Drawing.OfficeDrawing drawing = PdfReadDocument.Open(source).Pages[0].ToDrawing();
        OfficeIMO.Drawing.OfficeDrawingImage[] drawingImages = drawing.Images.ToArray();
        Assert.Equal(16, drawingImages.Length);
        Assert.All(drawingImages, image => Assert.Same(drawingImages[0].EncodedBytes, image.EncodedBytes));

        int hashCount = 0;
        PdfHtmlConverterExtensions.ImagePayloadHashObserverForTesting = () => hashCount++;
        try {
            PdfHtmlConversionResult html = PdfDocument.Load(new System.IO.MemoryStream(source))
                .ToHtmlResult(PdfHtmlExportOptions.CreatePositionedReviewProfile());
            Assert.Contains("pdf-page-appearance", html.Value, StringComparison.Ordinal);
        } finally {
            PdfHtmlConverterExtensions.ImagePayloadHashObserverForTesting = null;
        }

        Assert.Equal(2, hashCount); // One logical-read payload and one separately parsed visual-source payload.
    }

    [Fact]
    public void PositionedPageAppearanceObservesCancellationBeforeHashingANewImagePayload() {
        byte[] source = CreateRawImagePdf("q 40 0 0 20 20 30 cm /Im1 Do Q\n");
        using var cancellation = new System.Threading.CancellationTokenSource();
        PdfHtmlConverterExtensions.ImagePayloadHashObserverForTesting = cancellation.Cancel;
        try {
            Assert.Throws<OperationCanceledException>(() => PdfDocument.Load(new System.IO.MemoryStream(source))
                .ToHtmlResult(PdfHtmlExportOptions.CreatePositionedReviewProfile(), cancellation.Token));
        } finally {
            PdfHtmlConverterExtensions.ImagePayloadHashObserverForTesting = null;
        }
    }

    [Fact]
    public void PositionedPageAppearanceChargesInterpolatedDecodedImagesToOneAggregatePixelBudget() {
        byte[] tiff = OfficeIMO.Drawing.OfficeRasterImageEncoder.Encode(
            new OfficeIMO.Drawing.OfficeRasterImage(300, 200, OfficeIMO.OfficeColor.Red),
            OfficeIMO.OfficeImageExportFormat.Tiff);
        PdfExtractedImage first = new PdfExtractedImage(
            1, "Im1", 5, 300, 200, 24, "DeviceRGB", string.Empty,
            tiff, "tiff", "image/tiff", isImageFile: true, interpolate: true);
        PdfExtractedImage second = new PdfExtractedImage(
            1, "Im2", 6, 300, 200, 24, "DeviceRGB", string.Empty,
            tiff, "tiff", "image/tiff", isImageFile: true, interpolate: true);

        Assert.True(PdfHtmlConverterExtensions.CanRenderPageAppearanceImagesWithinBudgetForTesting(
            new[] { first }, 100_000));
        Assert.False(PdfHtmlConverterExtensions.CanRenderPageAppearanceImagesWithinBudgetForTesting(
            new[] { first, second }, 100_000));
    }

    [Fact]
    public void RotatedPageClipsAreComparedInTheSameVisualCoordinateSpaceAsImages() {
        // The clip hides more than half of the single source pixel, so no whole visible pixel remains.
        const string content = "q 0 0 150 50 re W n 40 0 0 80 20 20 cm /Im1 Do Q\n";
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(CreateRawImagePdf(content, pageEntries: "/Rotate 90"));
        PdfImagePlacement placement = Assert.Single(Assert.Single(Assert.Single(logical.Pages).Images).Placements);
        Assert.NotNull(placement.Clip);

        AssertRawImageOmittedAcrossEditableAdapters(logical, "pdf-image-clip-not-safely-editable", OfficeDiagnosticCodes.ImageClipNotSafelyEditable);
    }

    [Fact]
    public void RotatedPageClipThatContainsTheWholeImageRemainsEditable() {
        const string content = "q 0 0 80 120 re W n 40 0 0 80 20 20 cm /Im1 Do Q\n";
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(CreateRawImagePdf(content, pageEntries: "/Rotate 90"));

        PdfWordConversionResult word = logical.ConvertToWordWithEvidence();
        using (word.Value) {
            Assert.Single(word.Value.Images);
            Assert.DoesNotContain(word.Report.Warnings, static warning =>
                warning.Code == "pdf-image-clip-not-safely-editable");
        }
    }

    [Fact]
    public void UnsupportedImageBlendModesNeverEmbedRawPixelsAcrossEditableAdapters() {
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(CreateImageWithGraphicsStatePdf("/BM /DefinitelyUnsupported"));
        PdfImagePlacement placement = Assert.Single(Assert.Single(Assert.Single(logical.Pages).Images).Placements);
        Assert.True(placement.HasUnsupportedBlendMode);
        Assert.False(placement.HasUnsupportedPaintState);

        PdfWordConversionResult word = logical.ConvertToWordWithEvidence();
        using (word.Value) {
            Assert.Empty(word.Value.Images);
            Assert.Contains(word.Report.Warnings, static warning =>
                warning.Code == "pdf-image-unsupported-blend-mode-not-safely-editable" &&
                warning.LossKind == OfficeConversionLossKind.Omission);
        }

        PdfHtmlConversionResult html = logical.ToHtmlResult(new PdfHtmlExportOptions());
        Assert.DoesNotContain("data:image/", html.Value, StringComparison.Ordinal);
        Assert.Contains(html.Report.Warnings, static warning =>
            warning.Code == OfficeDiagnosticCodes.ImageUnsupportedBlendModeNotSafelyEditable &&
            warning.LossKind == OfficeConversionLossKind.Omission);

        PdfPowerPointConversionResult powerPoint = logical.ConvertToPowerPointWithEvidence(
            PdfPowerPointExportOptions.CreateEditableContent());
        using (powerPoint.Value) {
            Assert.Empty(powerPoint.Value.Slides.SelectMany(static slide => slide.Images));
            Assert.Contains(powerPoint.Report.Warnings, static warning =>
                warning.Code == "pdf-image-unsupported-blend-mode-not-safely-editable" &&
                warning.LossKind == OfficeConversionLossKind.Omission);
        }
    }

    [Fact]
    public void NonBlendGraphicsStateEntriesDoNotMasqueradeAsUnsupportedBlendModes() {
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(CreateImageWithGraphicsStatePdf("/SA true /SM 0.02 /AIS false"));
        PdfImagePlacement placement = Assert.Single(Assert.Single(Assert.Single(logical.Pages).Images).Placements);

        Assert.False(placement.HasUnsupportedBlendMode);
        Assert.True(placement.HasUnsupportedPaintState);
        Assert.False(placement.HasUnsupportedImagePaintEffect);
        PdfWordConversionResult word = logical.ConvertToWordWithEvidence();
        using (word.Value) {
            Assert.Single(word.Value.Images);
            Assert.DoesNotContain(word.Report.Warnings, static warning =>
                warning.Code == "pdf-image-unsupported-blend-mode-not-safely-editable");
        }
    }

    [Fact]
    public void NullBlendModeDoesNotCreateFalseImageLoss() {
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(CreateImageWithGraphicsStatePdf("/BM null"));
        PdfImagePlacement placement = Assert.Single(Assert.Single(Assert.Single(logical.Pages).Images).Placements);

        Assert.False(placement.HasUnsupportedBlendMode);
        PdfWordConversionResult word = logical.ConvertToWordWithEvidence();
        using (word.Value) {
            Assert.Single(word.Value.Images);
            Assert.DoesNotContain(word.Report.Warnings, static warning =>
                warning.Code == "pdf-image-unsupported-blend-mode-not-safely-editable");
        }
    }

    [Fact]
    public void NullBlendModePreservesAnInheritedNonNormalBlendMode() {
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(CreateRawImagePdf(
            "q /GS1 gs /GS2 gs 80 0 0 40 20 30 cm /Im1 Do Q\n",
            "/BM /Multiply",
            secondGraphicsStateEntries: "/BM null"));
        PdfImagePlacement placement = Assert.Single(Assert.Single(Assert.Single(logical.Pages).Images).Placements);

        Assert.Equal(OfficeIMO.Drawing.OfficeBlendMode.Multiply, placement.AuthoredBlendMode);
        Assert.False(placement.HasUnsupportedBlendMode);
    }

    [Theory]
    [InlineData("/TR << /FunctionType 2 /Domain [0 1] /C0 [0] /C1 [0] /N 1 >>")]
    [InlineData("/op true /OPM 1")]
    [InlineData("/OP true /OPM 1")]
    [InlineData("/AIS true /ca 0.5")]
    public void ImagePaintEffectsNeverExposeUntransformedRawPixelsAcrossEditableAdapters(string graphicsStateEntries) {
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(CreateImageWithGraphicsStatePdf(graphicsStateEntries));
        PdfImagePlacement placement = Assert.Single(Assert.Single(Assert.Single(logical.Pages).Images).Placements);

        Assert.True(placement.HasUnsupportedPaintState);
        Assert.True(placement.HasUnsupportedImagePaintEffect);
        AssertRawImageOmittedAcrossEditableAdapters(logical, "pdf-image-paint-effect-not-safely-editable", OfficeDiagnosticCodes.ImagePaintEffectNotSafelyEditable);
    }

    [Fact]
    public void ExplicitImagePaintEffectResetReplacesThePriorGraphicsState() {
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(CreateRawImagePdf(
            "q /GS1 gs /GS2 gs 80 0 0 40 20 30 cm /Im1 Do Q\n",
            "/op true /OPM 1 /AIS true",
            secondGraphicsStateEntries: "/op false /OPM 0 /AIS false"));
        PdfImagePlacement placement = Assert.Single(Assert.Single(Assert.Single(logical.Pages).Images).Placements);

        Assert.False(placement.HasUnsupportedImagePaintEffect);
        PdfWordConversionResult word = logical.ConvertToWordWithEvidence();
        using (word.Value) {
            Assert.Single(word.Value.Images);
            Assert.DoesNotContain(word.Report.Warnings, static warning =>
                warning.Code == "pdf-image-paint-effect-not-safely-editable");
        }
    }

    [Theory]
    [InlineData("/TR << /FunctionType 2 /Domain [0 1] /C0 [0] /C1 [0] /N 1 >>", "/TR2 /Identity")]
    [InlineData("/BG << /FunctionType 2 /Domain [0 1] /C0 [0] /C1 [0] /N 1 >>", "/BG2 /Default")]
    [InlineData("/UCR << /FunctionType 2 /Domain [0 1] /C0 [0] /C1 [0] /N 1 >>", "/UCR2 /Default")]
    [InlineData("/HT << /HalftoneType 5 >>", "/HT /Default")]
    public void NamedImagePaintEffectResetReplacesThePriorGraphicsState(
        string initialGraphicsState,
        string resetGraphicsState) {
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(CreateRawImagePdf(
            "q /GS1 gs /GS2 gs 80 0 0 40 20 30 cm /Im1 Do Q\n",
            initialGraphicsState,
            secondGraphicsStateEntries: resetGraphicsState));
        PdfImagePlacement placement = Assert.Single(Assert.Single(Assert.Single(logical.Pages).Images).Placements);

        Assert.False(placement.HasUnsupportedImagePaintEffect);
    }

    [Fact]
    public void PartialImagePaintEffectResetPreservesOtherActiveEffects() {
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(CreateRawImagePdf(
            "q /GS1 gs /GS2 gs 80 0 0 40 20 30 cm /Im1 Do Q\n",
            "/op true /AIS true /ca 0.5",
            secondGraphicsStateEntries: "/op false"));
        PdfImagePlacement placement = Assert.Single(Assert.Single(Assert.Single(logical.Pages).Images).Placements);

        Assert.True(placement.HasUnsupportedImagePaintEffect);
        AssertRawImageOmittedAcrossEditableAdapters(logical, "pdf-image-paint-effect-not-safely-editable", OfficeDiagnosticCodes.ImagePaintEffectNotSafelyEditable);
    }

    [Fact]
    public void OverprintModeWithoutActiveOverprintDoesNotCreateFalseImageLoss() {
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(CreateImageWithGraphicsStatePdf("/OPM 1"));
        PdfImagePlacement placement = Assert.Single(Assert.Single(Assert.Single(logical.Pages).Images).Placements);

        Assert.False(placement.HasUnsupportedImagePaintEffect);
        PdfWordConversionResult word = logical.ConvertToWordWithEvidence();
        using (word.Value) {
            Assert.Single(word.Value.Images);
        }
    }

    [Fact]
    public void AlphaIsShapeWithoutActiveTransparencyDoesNotCreateFalseImageLoss() {
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(CreateImageWithGraphicsStatePdf("/AIS true"));
        PdfImagePlacement placement = Assert.Single(Assert.Single(Assert.Single(logical.Pages).Images).Placements);

        Assert.False(placement.HasUnsupportedImagePaintEffect);
        PdfWordConversionResult word = logical.ConvertToWordWithEvidence();
        using (word.Value) {
            Assert.Single(word.Value.Images);
            Assert.DoesNotContain(word.Report.Warnings, static warning =>
                warning.Code == "pdf-image-paint-effect-not-safely-editable");
        }
    }

    [Theory]
    [InlineData("/op true", "/op null")]
    [InlineData("/TR << /FunctionType 2 /Domain [0 1] /C0 [0] /C1 [0] /N 1 >>", "/TR2 null")]
    [InlineData("/AIS true /ca 0.5", "/AIS null")]
    public void NullGraphicsStateEntriesPreserveInheritedImagePaintEffects(
        string initialGraphicsState,
        string nullGraphicsState) {
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(CreateRawImagePdf(
            "q /GS1 gs /GS2 gs 80 0 0 40 20 30 cm /Im1 Do Q\n",
            initialGraphicsState,
            secondGraphicsStateEntries: nullGraphicsState));
        PdfImagePlacement placement = Assert.Single(Assert.Single(Assert.Single(logical.Pages).Images).Placements);

        Assert.True(placement.HasUnsupportedImagePaintEffect);
        AssertRawImageOmittedAcrossEditableAdapters(
            logical,
            "pdf-image-paint-effect-not-safely-editable",
            OfficeDiagnosticCodes.ImagePaintEffectNotSafelyEditable);
    }

    [Fact]
    public void NestedFormCanExplicitlyResetInheritedImagePaintEffect() {
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(CreateNestedFormImageWithGraphicsStatePdf(
            outerGraphicsStateEntries: "/op true",
            innerGraphicsStateEntries: "/op false"));
        PdfImagePlacement placement = Assert.Single(Assert.Single(Assert.Single(logical.Pages).Images).Placements);

        Assert.False(placement.HasUnsupportedImagePaintEffect);
        PdfWordConversionResult word = logical.ConvertToWordWithEvidence();
        using (word.Value) {
            Assert.Single(word.Value.Images);
            Assert.DoesNotContain(word.Report.Warnings, static warning =>
                warning.Code == "pdf-image-paint-effect-not-safely-editable");
        }
    }

    [Fact]
    public void RetainedOverprintModeBecomesLossBearingWhenOverprintIsEnabledLater() {
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(CreateRawImagePdf(
            "q /GS1 gs /GS2 gs 80 0 0 40 20 30 cm /Im1 Do Q\n",
            "/OPM 1",
            secondGraphicsStateEntries: "/op true"));
        PdfImagePlacement placement = Assert.Single(Assert.Single(Assert.Single(logical.Pages).Images).Placements);

        Assert.True(placement.HasUnsupportedImagePaintEffect);
        AssertRawImageOmittedAcrossEditableAdapters(logical, "pdf-image-paint-effect-not-safely-editable", OfficeDiagnosticCodes.ImagePaintEffectNotSafelyEditable);
    }

    [Fact]
    public void FloatingPositionAndNaturalImageSizeCanBeSelectedIndependently() {
        byte[] source = CreateDocument()
            .Canvas(canvas => canvas.Image(Png, global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(30D), global::OfficeIMO.OfficeLength.Points(80D), global::OfficeIMO.OfficeLength.Points(40D)))
            .ToBytes();
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(source);

        PdfWordConversionResult word = logical.ConvertToWordWithEvidence(new PdfWordExportOptions {
            ImagePlacement = PdfWordImagePlacement.PositionedIntrinsicSize
        });
        using (word.Value) {
            OfficeIMO.Word.WordImage image = Assert.Single(word.Value.Images);
            Assert.Equal(OfficeIMO.Word.WordTextWrapping.InFrontOfText, image.WrapText);
            Assert.Equal(8D, (image.Width?.ToPixels()));
            Assert.Equal(4D, (image.Height?.ToPixels()));
            OfficeIMO.Word.WordParagraph anchor = Assert.Single(word.Value.Paragraphs);
            Assert.Equal(OfficeIMO.OfficeLineSpacing.Exact(OfficeLength.Points(0.05)), anchor.LineSpacing);
        }
    }

    [Fact]
    public void PreservedEditableGeometryUsesThePageUserUnitScale() {
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(CreateRawImagePdf(
            "q 80 0 0 40 20 30 cm /Im1 Do Q\n",
            pageEntries: "/UserUnit 2"));

        PdfWordConversionResult word = logical.ConvertToWordWithEvidence();
        using (word.Value) {
            OfficeIMO.Word.WordImage image = Assert.Single(word.Value.Images);
            Assert.Equal(80D * 2D * 96D / 72D, (image.Width?.ToPixels())!.Value, 6);
            Assert.Equal(40D * 2D * 96D / 72D, (image.Height?.ToPixels())!.Value, 6);
        }

        PdfHtmlConversionResult html = logical.ToHtmlResult(PdfHtmlExportOptions.CreatePositionedReviewProfile());
        Assert.Contains("style=\"width:320pt;height:320pt;\"", html.Value, StringComparison.Ordinal);
        Assert.Contains("width:160pt;height:80pt;", html.Value, StringComparison.Ordinal);
    }

    [Fact]
    public void WordFallsBackToInlineImagesWhenSourcePageSizeCannotBeApplied() {
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(CreateRawImagePdf(
            "q 80 0 0 40 1700 30 cm /Im1 Do Q\n",
            mediaBox: "[0 0 2000 800]"));

        PdfWordConversionResult word = logical.ConvertToWordWithEvidence();
        using (word.Value) {
            using var serialized = new MemoryStream(word.Value.ToBytes());
            using OfficeIMO.Word.WordDocument reopened = OfficeIMO.Word.WordDocument.Load(serialized);
            OfficeIMO.Word.WordImage image = Assert.Single(reopened.Images);
            Assert.Equal(OfficeIMO.Word.WordTextWrapping.InLineWithText, image.WrapText);
            Assert.Contains(word.Report.Warnings, static warning =>
                warning.Code == "pdf-source-page-size-not-applied");
        }
    }

    [Fact]
    public void WordRejectsSourcePageDimensionsThatRoundToZeroTwips() {
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(CreateRawTextPdf(
            "BT /F1 0.01 Tf 0 50 Td (Tiny page) Tj ET\n",
            mediaBox: "[0 0 0.024 100]"));

        PdfWordConversionResult word = logical.ConvertToWordWithEvidence();
        using (word.Value) {
            OfficeIMO.Word.WordSection section = Assert.Single(word.Value.Sections);
            Assert.True(checked((uint?)(section.PageSetup.Size.Width?.ToTwips())) > 0);
            Assert.True(checked((uint?)(section.PageSetup.Size.Height?.ToTwips())) > 0);
            Assert.Contains(word.Report.Warnings, static warning =>
                warning.Code == "pdf-source-page-size-not-applied" &&
                warning.LossKind == OfficeConversionLossKind.Approximation);
        }
    }

    [Fact]
    public void WordDoesNotUsePageRelativeImageAnchorsWhenSourcePageSizingIsDisabled() {
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(CreateRawImagePdf(
            "q 80 0 0 40 20 30 cm /Im1 Do Q\n"));

        PdfWordConversionResult word = logical.ConvertToWordWithEvidence(new PdfWordExportOptions {
            PreserveSourcePageSize = false
        });
        using (word.Value) {
            using var serialized = new MemoryStream(word.Value.ToBytes());
            using OfficeIMO.Word.WordDocument reopened = OfficeIMO.Word.WordDocument.Load(serialized);
            Assert.Equal(
                OfficeIMO.Word.WordTextWrapping.InLineWithText,
                Assert.Single(reopened.Images).WrapText);
        }
    }

    [Fact]
    public void PreservedWordPageSizeScalesEditableTypographyByThePageUserUnit() {
        const string marker = "Scaled user unit text";
        byte[] source = WithUserUnit(
            CreateDocument()
                .Paragraph(paragraph => paragraph.AddText(marker).FontSize(global::OfficeIMO.OfficeLength.Points(10D)))
                .ToBytes(),
            2D);
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(source);

        PdfWordConversionResult word = logical.ConvertToWordWithEvidence();
        using (word.Value) {
            OfficeIMO.Word.WordParagraph paragraph = Assert.Single(
                word.Value.Paragraphs,
                candidate => candidate.Text.Contains(marker, StringComparison.Ordinal));
            Assert.Equal(20D, paragraph.FontSize?.ToPoints());
        }

        PdfWordConversionResult unscaled = logical.ConvertToWordWithEvidence(new PdfWordExportOptions {
            PreserveSourcePageSize = false
        });
        using (unscaled.Value) {
            OfficeIMO.Word.WordParagraph paragraph = Assert.Single(
                unscaled.Value.Paragraphs,
                candidate => candidate.Text.Contains(marker, StringComparison.Ordinal));
            Assert.Equal(10D, paragraph.FontSize?.ToPoints());
        }
    }

    [Fact]
    public void WordBoundsUserUnitScaledEditableTypography() {
        const string marker = "Bounded user unit text";
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(CreateRawTextPdf(
            "BT /F1 50000 Tf 0 0 Td (" + marker + ") Tj ET\n",
            mediaBox: "[0 0 0.01 0.01]",
            pageEntries: "/UserUnit 75000"));
        Assert.Equal(50000D, Assert.Single(Assert.Single(logical.Pages).TextBlocks).FontSize);

        PdfWordConversionResult word = logical.ConvertToWordWithEvidence();
        using (word.Value) {
            using var serialized = new MemoryStream(word.Value.ToBytes());
            using OfficeIMO.Word.WordDocument reopened = OfficeIMO.Word.WordDocument.Load(serialized);
            OfficeIMO.Word.WordParagraph paragraph = Assert.Single(
                reopened.Paragraphs,
                candidate => candidate.Text.Contains(marker, StringComparison.Ordinal));
            Assert.Equal(4000D, paragraph.FontSize?.ToPoints());
        }
    }

    [Fact]
    public void WordDoesNotScaleLaterPageTypographyWhenPageBreaksAreNotPreserved() {
        const string firstMarker = "First page typography";
        const string secondMarker = "Second page typography";
        byte[] source = WithPageUserUnit(
            CreateDocument()
                .Paragraph(paragraph => paragraph.AddText(firstMarker).FontSize(global::OfficeIMO.OfficeLength.Points(10D)))
                .PageBreak()
                .Paragraph(paragraph => paragraph.AddText(secondMarker).FontSize(global::OfficeIMO.OfficeLength.Points(10D)))
                .ToBytes(),
            pageNumber: 2,
            userUnit: 2D);
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(source);

        PdfWordConversionResult word = logical.ConvertToWordWithEvidence(new PdfWordExportOptions {
            PreservePageBreaks = false,
            PreserveSourcePageSize = true
        });
        using (word.Value) {
            Assert.Equal(10D, Assert.Single(word.Value.Paragraphs,
                paragraph => paragraph.Text.Contains(firstMarker, StringComparison.Ordinal)).FontSize?.ToPoints());
            Assert.Equal(10D, Assert.Single(word.Value.Paragraphs,
                paragraph => paragraph.Text.Contains(secondMarker, StringComparison.Ordinal)).FontSize?.ToPoints());
            Assert.Single(word.Value.Sections);
        }
    }

    [Fact]
    public void PreservedWordPageSizeScalesImportedTableCellTypographyByThePageUserUnit() {
        byte[] source = WithUserUnit(
            CreateDocument()
                .Table(new[] {
                    new[] { "Item", "Amount" },
                    new[] { "Service", "42.00" }
                })
                .ToBytes(),
            2D);
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(source);
        Assert.NotEmpty(logical.Tables);
        // Cells keep the source cell font size, scaled by the page user unit.
        double sourceFontSize = logical.Pages[0].TextBlocks.First(static block => block.Text.Contains("Service", StringComparison.Ordinal)).FontSize;

        PdfWordConversionResult word = logical.ConvertToWordWithEvidence(PdfWordExportOptions.CreateTablesOnly());
        using (word.Value) {
            using var serialized = new MemoryStream(word.Value.ToBytes());
            using OfficeIMO.Word.WordDocument reopened = OfficeIMO.Word.WordDocument.Load(serialized);
            OfficeIMO.Word.WordTable table = Assert.Single(reopened.Tables);
            Assert.All(table.Rows.SelectMany(static row => row.Cells), cell =>
                Assert.All(cell.Paragraphs, paragraph => Assert.Equal(sourceFontSize * 2D, paragraph.FontSize?.ToPoints())));
        }
    }

    [Fact]
    public void WordBoundsUserUnitScaledImportedTableTypography() {
        byte[] source = WithUserUnitAndMediaBox(
            CreateDocument()
                .Table(new[] {
                    new[] { "Item", "Amount" },
                    new[] { "Service", "42.00" }
                })
                .ToBytes(),
            userUnit: 400D,
            width: 3.9D,
            height: 3.9D);
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(source);
        Assert.NotEmpty(logical.Tables);

        PdfWordConversionResult word = logical.ConvertToWordWithEvidence(PdfWordExportOptions.CreateTablesOnly());
        using (word.Value) {
            using var serialized = new MemoryStream(word.Value.ToBytes());
            using OfficeIMO.Word.WordDocument reopened = OfficeIMO.Word.WordDocument.Load(serialized);
            OfficeIMO.Word.WordTable table = Assert.Single(reopened.Tables);
            Assert.All(table.Rows.SelectMany(static row => row.Cells), static cell =>
                Assert.All(cell.Paragraphs, static paragraph => Assert.Equal(4000D, paragraph.FontSize?.ToPoints())));
        }
    }

    [Theory]
    [InlineData("q -80 0 0 40 100 30 cm /Im1 Do Q\n", true, false)]
    [InlineData("q 80 0 0 -40 20 70 cm /Im1 Do Q\n", false, true)]
    [InlineData("q -80 0 0 -40 100 70 cm /Im1 Do Q\n", true, true)]
    public void EditableOfficeAdaptersPreserveAxisAlignedImageReflections(
        string content,
        bool expectedHorizontalFlip,
        bool expectedVerticalFlip) {
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(CreateRawImagePdf(content));

        PdfWordConversionResult word = logical.ConvertToWordWithEvidence();
        using (word.Value) {
            using var serialized = new MemoryStream(word.Value.ToBytes());
            using OfficeIMO.Word.WordDocument reopened = OfficeIMO.Word.WordDocument.Load(serialized);
            OfficeIMO.Word.WordImage image = Assert.Single(reopened.Images);
            Assert.Equal(expectedHorizontalFlip, image.HorizontalFlip);
            Assert.Equal(expectedVerticalFlip, image.VerticalFlip);
        }

        PdfPowerPointConversionResult powerPoint = logical.ConvertToPowerPointWithEvidence(
            PdfPowerPointExportOptions.CreateEditableContent());
        using (powerPoint.Value) {
            using var serialized = new MemoryStream(powerPoint.Value.ToBytes());
            using OfficeIMO.PowerPoint.PowerPointDocument reopened =
                OfficeIMO.PowerPoint.PowerPointDocument.Load(serialized);
            OfficeIMO.PowerPoint.PowerPointImage picture = Assert.Single(Assert.Single(reopened.Slides).Images);
            Assert.Equal(expectedHorizontalFlip, picture.HorizontalFlip);
            Assert.Equal(expectedVerticalFlip, picture.VerticalFlip);
        }

        string scale = "transform:scale(" + (expectedHorizontalFlip ? "-1" : "1") + "," +
            (expectedVerticalFlip ? "-1" : "1") + ");";
        PdfHtmlConversionResult semantic = logical.ToHtmlResult(new PdfHtmlExportOptions());
        Assert.Contains(scale, semantic.Value, StringComparison.Ordinal);
        PdfHtmlConversionResult positioned = logical.ToHtmlResult(PdfHtmlExportOptions.CreatePositionedReviewProfile());
        Assert.Contains(scale, positioned.Value, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(90)]
    [InlineData(180)]
    [InlineData(270)]
    public void HtmlOmitsRawImageWhenPageRotationCannotOrientPixels(int pageRotation) {
        byte[] source = CreateRawImagePdf(
            "q -80 0 0 40 100 30 cm /Im1 Do Q\n",
            pageEntries: "/Rotate " + pageRotation.ToString(System.Globalization.CultureInfo.InvariantCulture));
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(source);

        foreach (PdfHtmlExportOptions options in new[] {
                     new PdfHtmlExportOptions(),
                     PdfHtmlExportOptions.CreatePositionedReviewProfile()
                 }) {
            PdfHtmlConversionResult html = logical.ToHtmlResult(options);
            Assert.DoesNotContain("data:image/", html.Value, StringComparison.Ordinal);
            Assert.Contains(html.Report.Warnings, static warning =>
                warning.Code == OfficeDiagnosticCodes.ImagePageRotationNotSafelyEditable &&
                warning.LossKind == OfficeConversionLossKind.Omission);
        }
    }

    [Fact]
    public void WordFloatingImagesUsePdfPaintOrderForTheirZOrder() {
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(CreateTwoRawImagePdf(
            "q 60 0 0 30 30 40 cm /Im2 Do Q\n" +
            "q 80 0 0 40 20 30 cm /Im1 Do Q\n"));
        PdfLogicalPage page = Assert.Single(logical.Pages);
        Assert.Equal(2, page.Images.Count);

        PdfWordConversionResult word = logical.ConvertToWordWithEvidence(new PdfWordExportOptions { ImagePlacement = PdfWordImagePlacement.Positioned });
        using (word.Value) {
            using var serialized = new MemoryStream(word.Value.ToBytes());
            using OfficeIMO.Word.WordDocument reopened = OfficeIMO.Word.WordDocument.Load(serialized);
            Assert.Equal(2, reopened.Images.Count);
            OfficeIMO.Word.WordImage front = Assert.Single(reopened.Images, static image => image.Width?.ToPixels() > 100D);
            OfficeIMO.Word.WordImage back = Assert.Single(reopened.Images, static image => image.Width?.ToPixels() < 100D);
            Assert.True(front.ZOrder > back.ZOrder);
        }
    }

    [Theory]
    [InlineData(90)]
    [InlineData(180)]
    [InlineData(270)]
    public void WordRotatesInlineImageWhenPageRotationSwapsVisualDimensions(int pageRotation) {
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(CreateRawImagePdf(
            "q 80 0 0 40 20 30 cm /Im1 Do Q\n",
            pageEntries: "/Rotate " + pageRotation.ToString(System.Globalization.CultureInfo.InvariantCulture)));

        PdfWordConversionResult word = logical.ConvertToWordWithEvidence();
        using (word.Value) {
            OfficeIMO.Word.WordImage image = Assert.Single(word.Value.Images);
            Assert.Equal(pageRotation, image.Rotation);
            Assert.Equal(80D * 96D / 72D, (image.Width?.ToPixels())!.Value, 6);
            Assert.Equal(40D * 96D / 72D, (image.Height?.ToPixels())!.Value, 6);

            using var stream = new MemoryStream(word.Value.ToBytes());
            using DocumentFormat.OpenXml.Packaging.WordprocessingDocument package =
                DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(stream, false);
            DocumentFormat.OpenXml.Drawing.Transform2D transform = Assert.Single(
                package.MainDocumentPart!.Document!.Descendants<DocumentFormat.OpenXml.Drawing.Transform2D>());
            Assert.Equal(pageRotation * 60000, transform.Rotation!.Value);
        }
    }

    [Theory]
    [InlineData(90)]
    [InlineData(180)]
    [InlineData(270)]
    public void PowerPointRotatesEditableImageWithThePdfPage(int pageRotation) {
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(CreateRawImagePdf(
            "q 80 0 0 40 20 30 cm /Im1 Do Q\n",
            pageEntries: "/Rotate " + pageRotation.ToString(System.Globalization.CultureInfo.InvariantCulture)));
        PdfLogicalPage page = Assert.Single(logical.Pages);
        PdfVisualBounds visual = page.TransformBoundsToVisual(20D, 30D, 100D, 70D);

        PdfPowerPointConversionResult result = logical.ConvertToPowerPointWithEvidence(
            PdfPowerPointExportOptions.CreateEditableContent());
        byte[] bytes;
        using (result.Value) {
            bytes = result.Value.ToBytes();
        }

        using var presentationStream = new MemoryStream(bytes);
        using OfficeIMO.PowerPoint.PowerPointDocument presentation =
            OfficeIMO.PowerPoint.PowerPointDocument.Load(presentationStream);
        OfficeIMO.PowerPoint.PowerPointImage picture = Assert.Single(Assert.Single(presentation.Slides).Images);
        double scale = presentation.SlideSize.Width.ToPoints() / 160D;
        Assert.Equal(pageRotation, picture.Rotation);
        Assert.Equal(80D * scale, picture.Width.ToPoints(), 4);
        Assert.Equal(40D * scale, picture.Height.ToPoints(), 4);
        Assert.Equal((visual.Left + visual.Width / 2D) * scale, picture.Left.ToPoints() + picture.Width.ToPoints() / 2D, 4);
        Assert.Equal((visual.Top + visual.Height / 2D) * scale, picture.Top.ToPoints() + picture.Height.ToPoints() / 2D, 4);
    }

    [Fact]
    public void FloatingImagePaintedBeforeOverlappingTextStaysBehindTheText() {
        byte[] source = CreateDocument()
            .Canvas(canvas => canvas
                .Image(Png, global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(30D), global::OfficeIMO.OfficeLength.Points(120D), global::OfficeIMO.OfficeLength.Points(80D))
                .Text("Foreground invoice text", global::OfficeIMO.OfficeLength.Points(30D), global::OfficeIMO.OfficeLength.Points(50D), global::OfficeIMO.OfficeLength.Points(100D), global::OfficeIMO.OfficeLength.Points(24D), fontSize: global::OfficeIMO.OfficeLength.Points(14D)))
            .ToBytes(options:new global::OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(source);
        PdfLogicalPage page = Assert.Single(logical.Pages);
        PdfImagePlacement placement = Assert.Single(Assert.Single(page.Images).Placements);
        PdfTextSpan[] textSpans = page.TextBlocks.SelectMany(static block => block.Spans).ToArray();
        Assert.NotEmpty(textSpans);
        Assert.All(textSpans, text => Assert.True(placement.PaintOrder < text.PaintOrder));

        PdfWordConversionResult word = logical.ConvertToWordWithEvidence();
        using (word.Value) {
            Assert.Equal(
                OfficeIMO.Word.WordTextWrapping.BehindText,
                Assert.Single(word.Value.Images).WrapText);
        }
    }

    [Fact]
    public void FloatingImagePaintedAfterOverlappingTextStaysInFrontOfTheText() {
        byte[] source = CreateDocument()
            .Canvas(canvas => canvas
                .Text("Background invoice text", global::OfficeIMO.OfficeLength.Points(30D), global::OfficeIMO.OfficeLength.Points(50D), global::OfficeIMO.OfficeLength.Points(100D), global::OfficeIMO.OfficeLength.Points(24D), fontSize: global::OfficeIMO.OfficeLength.Points(14D))
                .Image(Png, global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(30D), global::OfficeIMO.OfficeLength.Points(120D), global::OfficeIMO.OfficeLength.Points(80D)))
            .ToBytes(options:new global::OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(source);
        PdfLogicalPage page = Assert.Single(logical.Pages);
        PdfImagePlacement placement = Assert.Single(Assert.Single(page.Images).Placements);
        PdfTextSpan[] textSpans = page.TextBlocks.SelectMany(static block => block.Spans).ToArray();
        Assert.NotEmpty(textSpans);
        Assert.All(textSpans, text => Assert.True(text.PaintOrder < placement.PaintOrder));

        // An image painted over text floats only when positioned placement is requested; by default it is
        // placed inline so reflowed text stays readable.
        PdfWordConversionResult word = logical.ConvertToWordWithEvidence(new PdfWordExportOptions { ImagePlacement = PdfWordImagePlacement.Positioned });
        using (word.Value) {
            Assert.Equal(
                OfficeIMO.Word.WordTextWrapping.InFrontOfText,
                Assert.Single(word.Value.Images).WrapText);
        }
    }

    [Fact]
    public void FloatingImageInterleavedWithOverlappingTextReportsApproximation() {
        byte[] source = CreateDocument()
            .Canvas(canvas => canvas
                .Text("Background invoice text", global::OfficeIMO.OfficeLength.Points(30D), global::OfficeIMO.OfficeLength.Points(50D), global::OfficeIMO.OfficeLength.Points(100D), global::OfficeIMO.OfficeLength.Points(24D), fontSize: global::OfficeIMO.OfficeLength.Points(14D))
                .Image(Png, global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(30D), global::OfficeIMO.OfficeLength.Points(120D), global::OfficeIMO.OfficeLength.Points(80D))
                .Text("Foreground invoice text", global::OfficeIMO.OfficeLength.Points(30D), global::OfficeIMO.OfficeLength.Points(50D), global::OfficeIMO.OfficeLength.Points(100D), global::OfficeIMO.OfficeLength.Points(24D), fontSize: global::OfficeIMO.OfficeLength.Points(14D)))
            .ToBytes(options:new global::OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(source);
        PdfLogicalPage page = Assert.Single(logical.Pages);
        PdfImagePlacement placement = Assert.Single(Assert.Single(page.Images).Placements);
        PdfTextSpan[] textSpans = page.TextBlocks.SelectMany(static block => block.Spans).ToArray();
        Assert.Contains(textSpans, text => text.PaintOrder < placement.PaintOrder);
        Assert.Contains(textSpans, text => text.PaintOrder > placement.PaintOrder);

        PdfWordConversionResult word = logical.ConvertToWordWithEvidence();
        using (word.Value) {
            Assert.Equal(
                OfficeIMO.Word.WordTextWrapping.BehindText,
                Assert.Single(word.Value.Images).WrapText);
            Assert.Contains(word.Report.Warnings, static warning =>
                warning.Code == "pdf-image-text-paint-order-approximated" &&
                warning.LossKind == OfficeConversionLossKind.Approximation);
        }
    }

    [Fact]
    public void NonDefaultImageOpacityIsMappedAcrossEditableAdapters() {
        byte[] source = CreateDocument()
            .Canvas(canvas => canvas.Effect(
                OfficeIMO.Drawing.OfficeTransform.Identity,
                0.5D,
                effect => effect.Image(Png, global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(30D), global::OfficeIMO.OfficeLength.Points(80D), global::OfficeIMO.OfficeLength.Points(40D))))
            .ToBytes();
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(source);

        PdfWordConversionResult word = logical.ConvertToWordWithEvidence();
        using (word.Value) {
            Assert.Equal(50, Assert.Single(word.Value.Images).Transparency);
            Assert.Contains(word.Report.Warnings, static warning =>
                warning.Code == "pdf-image-opacity-mapped" &&
                warning.LossKind == OfficeConversionLossKind.None);
        }

        PdfHtmlConversionResult html = logical.ToHtmlResult(new PdfHtmlExportOptions());
        Assert.Contains("style=\"opacity:0.5;\"", html.Value, StringComparison.Ordinal);
        Assert.Contains(html.Report.Warnings, static warning =>
            warning.Code == OfficeDiagnosticCodes.ImageOpacityMapped &&
            warning.LossKind == OfficeConversionLossKind.None);

        PdfHtmlExportOptions semanticPlaceholderOptions = new PdfHtmlExportOptions();
        semanticPlaceholderOptions.ImageExportMode = OfficeImageExportMode.Placeholder;
        PdfHtmlConversionResult semanticPlaceholder = logical.ToHtmlResult(semanticPlaceholderOptions);
        Assert.DoesNotContain(semanticPlaceholder.Report.Warnings, static warning =>
            warning.Code is OfficeDiagnosticCodes.ImageOpacityMapped or OfficeDiagnosticCodes.ImageBlendModeApproximated);

        PdfHtmlExportOptions positionedPlaceholderOptions = PdfHtmlExportOptions.CreatePositionedReviewProfile();
        positionedPlaceholderOptions.ImageExportMode = OfficeImageExportMode.Placeholder;
        PdfHtmlConversionResult positionedPlaceholder = logical.ToHtmlResult(positionedPlaceholderOptions);
        Assert.DoesNotContain(positionedPlaceholder.Report.Warnings, static warning =>
            warning.Code is OfficeDiagnosticCodes.ImageOpacityMapped or OfficeDiagnosticCodes.ImageBlendModeApproximated);

        PdfPowerPointConversionResult powerPoint = logical.ConvertToPowerPointWithEvidence(
            PdfPowerPointExportOptions.CreateEditableContent());
        using (powerPoint.Value) {
            Assert.Equal(0.5D, Assert.Single(Assert.Single(powerPoint.Value.Slides).Images).FillOpacity);
            Assert.Contains(powerPoint.Report.Warnings, static warning =>
                warning.Code == "pdf-image-opacity-mapped" &&
                warning.LossKind == OfficeConversionLossKind.None);
        }
    }

    [Fact]
    public void VeryLowNonzeroImageOpacityIsReportedWhenOfficePrecisionOmitsIt() {
        byte[] source = CreateRawImagePdf(
            "q /GS1 gs 80 0 0 40 20 30 cm /Im1 Do Q\n",
            "/ca 0.0000004");
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(source);
        Assert.Equal(0.0000004D, Assert.Single(Assert.Single(logical.Pages).Images).Placements[0].EffectiveOpacity, 10);

        PdfWordConversionResult word = logical.ConvertToWordWithEvidence();
        using (word.Value) {
            Assert.Equal(100, Assert.Single(word.Value.Images).Transparency);
            Assert.Contains(word.Report.Warnings, static warning =>
                warning.Code == "pdf-image-opacity-mapped" &&
                warning.LossKind == OfficeConversionLossKind.Omission &&
                warning.Details["MappedTransparencyPercent"] == "100");
            Assert.True(word.Report.HasLoss);
            Assert.ThrowsAny<OfficeConversionException>(() => word.ThrowIfLoss());
        }

        PdfPowerPointConversionResult powerPoint = logical.ConvertToPowerPointWithEvidence(
            PdfPowerPointExportOptions.CreateEditableContent());
        using (powerPoint.Value) {
            Assert.Equal(0D, Assert.Single(Assert.Single(powerPoint.Value.Slides).Images).FillOpacity);
            Assert.Contains(powerPoint.Report.Warnings, static warning =>
                warning.Code == "pdf-image-opacity-mapped" &&
                warning.LossKind == OfficeConversionLossKind.Omission &&
                warning.Details["MappedTransparencyPercent"] == "100");
            Assert.True(powerPoint.Report.HasLoss);
            Assert.ThrowsAny<OfficeConversionException>(() => powerPoint.ThrowIfLoss());
        }

        PdfHtmlConversionResult semanticHtml = logical.ToHtmlResult(new PdfHtmlExportOptions());
        Assert.Contains("opacity:4E-07;", semanticHtml.Value, StringComparison.Ordinal);
        Assert.Contains(semanticHtml.Report.Warnings, static warning =>
            warning.Code == OfficeDiagnosticCodes.ImageOpacityMapped &&
            warning.LossKind == OfficeConversionLossKind.None);

        PdfHtmlConversionResult positionedHtml = logical.ToHtmlResult(PdfHtmlExportOptions.CreatePositionedReviewProfile());
        Assert.Contains("opacity:4E-07;", positionedHtml.Value, StringComparison.Ordinal);
        Assert.Contains(positionedHtml.Report.Warnings, static warning =>
            warning.Code == OfficeDiagnosticCodes.ImageOpacityMapped &&
            warning.LossKind == OfficeConversionLossKind.None);
    }

    [Fact]
    public void PowerPointDoesNotReportMappedEffectsWhenImagePayloadIsOmitted() {
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(CreateRawImagePdf(
            "q /GS1 gs 80 0 0 40 20 30 cm /Im1 Do Q\n",
            "/ca 0.5",
            imageMask: true));
        Assert.Equal(0.5D, Assert.Single(Assert.Single(Assert.Single(logical.Pages).Images).Placements).EffectiveOpacity);

        PdfPowerPointConversionResult powerPoint = logical.ConvertToPowerPointWithEvidence(
            PdfPowerPointExportOptions.CreateEditableContent());
        using (powerPoint.Value) {
            Assert.Empty(powerPoint.Value.Slides.SelectMany(static slide => slide.Images));
            Assert.DoesNotContain(powerPoint.Report.Warnings, static warning =>
                warning.Code is "pdf-image-opacity-mapped" or "pdf-image-blend-mode-approximated");
        }
    }

    [Fact]
    public void Jpeg2000WithUnappliedDecodeNeverExposesRawPixelsAcrossEditableAdapters() {
        byte[] jpx = File.ReadAllBytes(Path.Combine(
            AppContext.BaseDirectory,
            "Pdf",
            "Fixtures",
            "Interoperability",
            "Scans",
            "red-rgb.jp2"));
        byte[] source = CreateRawImagePdf(
            "q 80 0 0 40 20 30 cm /Im1 Do Q\n",
            imageBytes: jpx,
            imageDefinition: "/ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /JPXDecode /Decode [1 0 1 0 1 0]");
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(source);
        PdfLogicalImage image = Assert.Single(Assert.Single(logical.Pages).Images);
        Assert.True(image.SourceImage.IsImageFile);
        Assert.True(image.SourceImage.HasExplicitDecode);
        Assert.True(image.SourceImage.HasUnsafePassThroughDecode);
        Assert.Equal("image/jp2", image.SourceImage.ContentType);

        AssertRawImageOmittedAcrossEditableAdapters(
            logical,
            "pdf-image-decode-not-safely-editable",
            OfficeDiagnosticCodes.ImageDecodeNotSafelyEditable);

        PdfHtmlConversionResult positioned = PdfDocument.Load(new System.IO.MemoryStream(source))
            .ToHtmlResult(PdfHtmlExportOptions.CreatePositionedReviewProfile());
        Assert.DoesNotContain("data:image/", positioned.Value, StringComparison.Ordinal);
        Assert.DoesNotContain("pdf-page-appearance", positioned.Value, StringComparison.Ordinal);
        Assert.Contains(positioned.Report.Warnings, static warning =>
            warning.Code == OfficeDiagnosticCodes.PageAppearanceUnsafeImageFallback &&
            warning.LossKind == OfficeConversionLossKind.None);
    }

    [Fact]
    public void Jpeg2000IdentityDecodeRemainsPortableAcrossEditableAdapters() {
        byte[] jpx = File.ReadAllBytes(Path.Combine(
            AppContext.BaseDirectory,
            "Pdf",
            "Fixtures",
            "Interoperability",
            "Scans",
            "red-rgb.jp2"));
        byte[] source = CreateRawImagePdf(
            "q 80 0 0 40 20 30 cm /Im1 Do Q\n",
            imageBytes: jpx,
            imageDefinition: "/ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /JPXDecode /Decode [0 1 0 1 0 1]");
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(source);
        PdfLogicalImage image = Assert.Single(Assert.Single(logical.Pages).Images);
        Assert.True(image.SourceImage.IsImageFile);
        Assert.True(image.SourceImage.HasExplicitDecode);
        Assert.False(image.SourceImage.HasUnsafePassThroughDecode);
        Assert.Equal(OfficeIMO.OfficeImageFormat.Jpeg2000, OfficeIMO.OfficeImageReader.Identify(jpx).Format);

        PdfHtmlConversionResult html = logical.ToHtmlResult(new PdfHtmlExportOptions());
        Assert.DoesNotContain("data:image/jp2;base64,", html.Value, StringComparison.Ordinal);
        Assert.Contains(html.Report.Warnings, static warning =>
            warning.Code == OfficeDiagnosticCodes.ImageDataUnavailable && warning.LossKind == OfficeConversionLossKind.Omission);
        Assert.DoesNotContain(html.Report.Warnings, static warning => warning.Code == OfficeDiagnosticCodes.ImageDecodeNotSafelyEditable);

        PdfWordConversionResult word = logical.ConvertToWordWithEvidence();
        using (word.Value) {
            using var serialized = new MemoryStream(word.Value.ToBytes());
            using OfficeIMO.Word.WordDocument reopened = OfficeIMO.Word.WordDocument.Load(serialized);
            Assert.Single(reopened.Images);
            Assert.Equal(jpx, Assert.Single(reopened.Images).ToBytes());
            Assert.Empty(reopened.ValidateDocument());
            Assert.DoesNotContain(word.Report.Warnings, static warning => warning.Code == "pdf-image-decode-not-safely-editable");
        }

        PdfPowerPointConversionResult powerPoint = logical.ConvertToPowerPointWithEvidence(
            PdfPowerPointExportOptions.CreateEditableContent());
        using (powerPoint.Value) {
            using var serialized = new MemoryStream(powerPoint.Value.ToBytes());
            using OfficeIMO.PowerPoint.PowerPointDocument reopened = OfficeIMO.PowerPoint.PowerPointDocument.Load(serialized);
            OfficeIMO.PowerPoint.PowerPointImage picture = Assert.Single(
                reopened.Slides.SelectMany(static slide => slide.Images));
            Assert.Equal("image/jp2", picture.ContentType);
            Assert.Equal(jpx, picture.ToBytes());
            Assert.Empty(reopened.ValidateDocument());
            Assert.DoesNotContain(powerPoint.Report.Warnings, static warning => warning.Code == "pdf-image-decode-not-safely-editable");
        }
    }

    [Theory]
    [InlineData("42")]
    [InlineData("99 0 R")]
    public void Jpeg2000WithMalformedDecodeIsClassifiedUnsafe(string decodeValue) {
        byte[] jpx = File.ReadAllBytes(Path.Combine(
            AppContext.BaseDirectory,
            "Pdf",
            "Fixtures",
            "Interoperability",
            "Scans",
            "red-rgb.jp2"));
        byte[] source = CreateRawImagePdf(
            "q 80 0 0 40 20 30 cm /Im1 Do Q\n",
            imageBytes: jpx,
            imageDefinition: "/ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /JPXDecode /Decode " + decodeValue);
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(source);
        PdfLogicalImage image = Assert.Single(Assert.Single(logical.Pages).Images);
        Assert.True(image.SourceImage.IsImageFile);
        Assert.False(image.SourceImage.HasExplicitDecode);
        Assert.True(image.SourceImage.HasUnsafePassThroughDecode);

        AssertRawImageOmittedAcrossEditableAdapters(
            logical,
            "pdf-image-decode-not-safely-editable",
            OfficeDiagnosticCodes.ImageDecodeNotSafelyEditable);
    }

    [Fact]
    public void RawJpeg2000CodestreamIsNotEmbeddedAsAJP2FileAcrossEditableAdapters() {
        byte[] container = File.ReadAllBytes(Path.Combine(
            AppContext.BaseDirectory,
            "Pdf",
            "Fixtures",
            "Interoperability",
            "Scans",
            "red-rgb.jp2"));
        int codestream = Enumerable.Range(0, container.Length - 3).Single(index =>
            container[index] == 0xFF && container[index + 1] == 0x4F &&
            container[index + 2] == 0xFF && container[index + 3] == 0x51);
        byte[] rawCodestream = container.Skip(codestream).ToArray();
        byte[] source = CreateRawImagePdf(
            "q 80 0 0 40 20 30 cm /Im1 Do Q\n",
            imageBytes: rawCodestream,
            imageDefinition: "/ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /JPXDecode");
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(source);
        PdfLogicalImage image = Assert.Single(Assert.Single(logical.Pages).Images);
        Assert.True(image.SourceImage.IsImageFile);
        Assert.Equal("j2c", image.SourceImage.FileExtension);
        Assert.Equal("image/j2c", image.SourceImage.ContentType);
        Assert.Equal(rawCodestream, image.SourceImage.Bytes);

        AssertJpeg2000PayloadNotEmbeddedAcrossEditableAdapters(logical);
    }

    [Theory]
    [InlineData("/ColorSpace null")]
    [InlineData("/ColorSpace [/Indexed /DeviceRGB 1 <000000FFFFFF>]")]
    public void Jpeg2000WithUnsupportedExplicitPdfColorSpaceIsNotEmbeddedAcrossEditableAdapters(string colorSpace) {
        byte[] jpx = File.ReadAllBytes(Path.Combine(
            AppContext.BaseDirectory, "Pdf", "Fixtures", "Interoperability", "Scans", "red-rgb.jp2"));
        byte[] source = CreateRawImagePdf(
            "q 80 0 0 40 20 30 cm /Im1 Do Q\n",
            imageBytes: jpx,
            imageDefinition: colorSpace + " /BitsPerComponent 8 /Filter /JPXDecode");
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(source);
        PdfLogicalImage image = Assert.Single(Assert.Single(logical.Pages).Images);
        Assert.False(image.SourceImage.IsImageFile);

        AssertJpeg2000PayloadNotEmbeddedAcrossEditableAdapters(logical);
    }

    [Fact]
    public void MalformedJp2ContainerIsNotEmbeddedAcrossEditableAdapters() {
        byte[] container = File.ReadAllBytes(Path.Combine(
            AppContext.BaseDirectory,
            "Pdf",
            "Fixtures",
            "Interoperability",
            "Scans",
            "red-rgb.jp2"));
        int size = Enumerable.Range(0, container.Length - 1).First(index =>
            container[index] == 0xFF && container[index + 1] == 0x51);
        container[size + 38] = 0; // Csiz declares no components, which no decoder can reconstruct.
        container[size + 39] = 0;
        byte[] source = CreateRawImagePdf(
            "q 80 0 0 40 20 30 cm /Im1 Do Q\n",
            imageBytes: container,
            imageDefinition: "/ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /JPXDecode");
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(source);
        PdfLogicalImage image = Assert.Single(Assert.Single(logical.Pages).Images);
        Assert.False(image.SourceImage.IsImageFile);

        AssertJpeg2000PayloadNotEmbeddedAcrossEditableAdapters(logical);
    }

    [Fact]
    public void Jpeg2000NullDecodeDoesNotTriggerUnappliedDecodeLoss() {
        byte[] jpx = File.ReadAllBytes(Path.Combine(
            AppContext.BaseDirectory,
            "Pdf",
            "Fixtures",
            "Interoperability",
            "Scans",
            "red-rgb.jp2"));
        byte[] source = CreateRawImagePdf(
            "q 80 0 0 40 20 30 cm /Im1 Do Q\n",
            imageBytes: jpx,
            imageDefinition: "/ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /JPXDecode /Decode null");
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(source);
        PdfLogicalImage image = Assert.Single(Assert.Single(logical.Pages).Images);
        Assert.False(image.SourceImage.HasExplicitDecode);
        Assert.False(image.SourceImage.HasUnsafePassThroughDecode);

        PdfHtmlConversionResult html = logical.ToHtmlResult(new PdfHtmlExportOptions());
        Assert.DoesNotContain("data:image/jp2;base64,", html.Value, StringComparison.Ordinal);
        Assert.Contains(html.Report.Warnings, static warning =>
            warning.Code == OfficeDiagnosticCodes.ImageDataUnavailable && warning.LossKind == OfficeConversionLossKind.Omission);
        Assert.DoesNotContain(html.Report.Warnings, static warning => warning.Code == OfficeDiagnosticCodes.ImageDecodeNotSafelyEditable);

        PdfWordConversionResult word = logical.ConvertToWordWithEvidence();
        using (word.Value) {
            Assert.DoesNotContain(word.Report.Warnings, static warning => warning.Code == "pdf-image-decode-not-safely-editable");
        }

        PdfPowerPointConversionResult powerPoint = logical.ConvertToPowerPointWithEvidence(
            PdfPowerPointExportOptions.CreateEditableContent());
        using (powerPoint.Value) {
            Assert.DoesNotContain(powerPoint.Report.Warnings, static warning => warning.Code == "pdf-image-decode-not-safely-editable");
        }
    }

    private static PdfDocument CreateDocument() => PdfDocument.Create(new PdfCreateOptions { BackgroundColor = null,
        PageSetup = {
            Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(160D), global::OfficeIMO.OfficeLength.Points(160D)),
            Margins = { Left = global::OfficeIMO.OfficeLength.Points(0D), Right = global::OfficeIMO.OfficeLength.Points(0D), Top = global::OfficeIMO.OfficeLength.Points(0D), Bottom = global::OfficeIMO.OfficeLength.Points(0D) }
        }
    });

    private static void AssertRawImageOmittedAcrossEditableAdapters(
        PdfDocumentReadResult logical,
        string officeWarningCode,
        string htmlWarningCode) {
        PdfWordConversionResult word = logical.ConvertToWordWithEvidence();
        using (word.Value) {
            Assert.Empty(word.Value.Images);
            Assert.Contains(word.Report.Warnings, warning =>
                warning.Code == officeWarningCode && warning.LossKind == OfficeConversionLossKind.Omission);
        }

        PdfHtmlConversionResult html = logical.ToHtmlResult(new PdfHtmlExportOptions());
        Assert.DoesNotContain("data:image/", html.Value, StringComparison.Ordinal);
        Assert.Contains(html.Report.Warnings, warning =>
            warning.Code == htmlWarningCode && warning.LossKind == OfficeConversionLossKind.Omission);

        PdfPowerPointConversionResult powerPoint = logical.ConvertToPowerPointWithEvidence(
            PdfPowerPointExportOptions.CreateEditableContent());
        using (powerPoint.Value) {
            Assert.Empty(powerPoint.Value.Slides.SelectMany(static slide => slide.Images));
            Assert.Contains(powerPoint.Report.Warnings, warning =>
                warning.Code == officeWarningCode && warning.LossKind == OfficeConversionLossKind.Omission);
        }
    }

    private static void AssertJpeg2000PayloadNotEmbeddedAcrossEditableAdapters(PdfDocumentReadResult logical) {
        PdfHtmlConversionResult html = logical.ToHtmlResult(new PdfHtmlExportOptions());
        Assert.DoesNotContain("data:image/jp2", html.Value, StringComparison.Ordinal);
        Assert.DoesNotContain("data:image/j2c", html.Value, StringComparison.Ordinal);
        Assert.True(html.HasLoss);

        PdfWordConversionResult word = logical.ConvertToWordWithEvidence();
        using (word.Value) {
            Assert.Empty(word.Value.Images);
            Assert.True(word.HasLoss);
        }

        PdfPowerPointConversionResult powerPoint = logical.ConvertToPowerPointWithEvidence(
            PdfPowerPointExportOptions.CreateEditableContent());
        using (powerPoint.Value) {
            Assert.Empty(powerPoint.Value.Slides.SelectMany(static slide => slide.Images));
            Assert.True(powerPoint.HasLoss);
        }
    }

    private static byte[] CreateImageWithGraphicsStatePdf(string graphicsStateEntries) =>
        CreateRawImagePdf(
            "q /GS1 gs 80 0 0 40 20 30 cm /Im1 Do Q\n",
            graphicsStateEntries);

    private static byte[] WithUserUnit(byte[] source, double userUnit) =>
        PdfDocumentObjectGraphRewriter.Rewrite(source, null, null, (objects, security) => {
            PdfIndirectObject page = Assert.Single(objects.Values, static item =>
                item.Value is PdfDictionary dictionary &&
                string.Equals(dictionary.Get<PdfName>("Type")?.Name, "Page", StringComparison.Ordinal));
            Assert.IsType<PdfDictionary>(page.Value).Items["UserUnit"] = new PdfNumber(userUnit);
            return security.InfoObjectNumber;
        });

    private static byte[] WithPageUserUnit(byte[] source, int pageNumber, double userUnit) =>
        PdfDocumentObjectGraphRewriter.Rewrite(source, null, null, (objects, security) => {
            PdfIndirectObject[] pages = objects.Values
                .Where(static item => item.Value is PdfDictionary dictionary &&
                    string.Equals(dictionary.Get<PdfName>("Type")?.Name, "Page", StringComparison.Ordinal))
                .OrderBy(static item => item.ObjectNumber)
                .ToArray();
            Assert.InRange(pageNumber, 1, pages.Length);
            Assert.IsType<PdfDictionary>(pages[pageNumber - 1].Value).Items["UserUnit"] = new PdfNumber(userUnit);
            return security.InfoObjectNumber;
        });

    private static byte[] WithUserUnitAndMediaBox(byte[] source, double userUnit, double width, double height) =>
        PdfDocumentObjectGraphRewriter.Rewrite(source, null, null, (objects, security) => {
            PdfIndirectObject page = Assert.Single(objects.Values, static item =>
                item.Value is PdfDictionary dictionary &&
                string.Equals(dictionary.Get<PdfName>("Type")?.Name, "Page", StringComparison.Ordinal));
            PdfDictionary dictionary = Assert.IsType<PdfDictionary>(page.Value);
            dictionary.Items["UserUnit"] = new PdfNumber(userUnit);
            var mediaBox = new PdfArray();
            mediaBox.Items.Add(new PdfNumber(0D));
            mediaBox.Items.Add(new PdfNumber(0D));
            mediaBox.Items.Add(new PdfNumber(width));
            mediaBox.Items.Add(new PdfNumber(height));
            dictionary.Items["MediaBox"] = mediaBox;
            return security.InfoObjectNumber;
        });

    private static byte[] CreateNestedFormImageWithGraphicsStatePdf(
        string outerGraphicsStateEntries,
        string innerGraphicsStateEntries) {
        byte[] pageContent = System.Text.Encoding.ASCII.GetBytes("q /GS1 gs /Fm1 Do Q\n");
        byte[] formContent = System.Text.Encoding.ASCII.GetBytes("q /GS2 gs 80 0 0 40 20 30 cm /Im1 Do Q\n");
        byte[] imageBytes = { 255, 0, 0 };
        using var output = new MemoryStream();
        WriteAscii(output, "%PDF-1.7\n");
        WriteAscii(output, "1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n");
        WriteAscii(output, "2 0 obj\n<< /Type /Pages /Count 1 /Kids [3 0 R] >>\nendobj\n");
        WriteAscii(output, "3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 160 160] /Resources << /XObject << /Fm1 5 0 R >> /ExtGState << /GS1 7 0 R >> >> /Contents 4 0 R >>\nendobj\n");
        WriteAscii(output, "4 0 obj\n<< /Length " + pageContent.Length + " >>\nstream\n");
        output.Write(pageContent, 0, pageContent.Length);
        WriteAscii(output, "endstream\nendobj\n");
        WriteAscii(output, "5 0 obj\n<< /Type /XObject /Subtype /Form /BBox [0 0 160 160] /Resources << /XObject << /Im1 6 0 R >> /ExtGState << /GS2 8 0 R >> >> /Length " + formContent.Length + " >>\nstream\n");
        output.Write(formContent, 0, formContent.Length);
        WriteAscii(output, "endstream\nendobj\n");
        WriteAscii(output, "6 0 obj\n<< /Type /XObject /Subtype /Image /Width 1 /Height 1 /ColorSpace /DeviceRGB /BitsPerComponent 8 /Length 3 >>\nstream\n");
        output.Write(imageBytes, 0, imageBytes.Length);
        WriteAscii(output, "\nendstream\nendobj\n");
        WriteAscii(output, "7 0 obj\n<< /Type /ExtGState " + outerGraphicsStateEntries + " >>\nendobj\n");
        WriteAscii(output, "8 0 obj\n<< /Type /ExtGState " + innerGraphicsStateEntries + " >>\nendobj\n");
        WriteAscii(output, "trailer\n<< /Root 1 0 R /Size 9 >>\n%%EOF\n");
        return output.ToArray();
    }

    private static byte[] CreateThreePageRawJpeg2000Pdf() {
        byte[] container = File.ReadAllBytes(Path.Combine(
            AppContext.BaseDirectory, "Pdf", "Fixtures", "Interoperability", "Scans", "red-rgb.jp2"));
        int codestream = Enumerable.Range(0, container.Length - 3).Single(index =>
            container[index] == 0xFF && container[index + 1] == 0x4F &&
            container[index + 2] == 0xFF && container[index + 3] == 0x51);
        byte[] image = container.Skip(codestream).ToArray();
        const string first = "BT /F1 12 Tf 10 100 Td (First page) Tj ET";
        const string middle = "q 80 0 0 40 20 30 cm /Im1 Do Q";
        const string third = "BT /F1 12 Tf 10 100 Td (Third page) Tj ET";
        using var output = new MemoryStream();
        WriteAscii(output, "%PDF-1.7\n");
        WriteAscii(output, "1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n");
        WriteAscii(output, "2 0 obj\n<< /Type /Pages /Count 3 /Kids [3 0 R 4 0 R 5 0 R] >>\nendobj\n");
        WriteAscii(output, "3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 160 160] /Resources << /Font << /F1 9 0 R >> >> /Contents 6 0 R >>\nendobj\n");
        WriteAscii(output, "4 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 160 160] /Resources << /XObject << /Im1 10 0 R >> >> /Contents 7 0 R >>\nendobj\n");
        WriteAscii(output, "5 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 160 160] /Resources << /Font << /F1 9 0 R >> >> /Contents 8 0 R >>\nendobj\n");
        WriteAscii(output, "6 0 obj\n<< /Length " + first.Length + " >>\nstream\n" + first + "\nendstream\nendobj\n");
        WriteAscii(output, "7 0 obj\n<< /Length " + middle.Length + " >>\nstream\n" + middle + "\nendstream\nendobj\n");
        WriteAscii(output, "8 0 obj\n<< /Length " + third.Length + " >>\nstream\n" + third + "\nendstream\nendobj\n");
        WriteAscii(output, "9 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>\nendobj\n");
        WriteAscii(output, "10 0 obj\n<< /Type /XObject /Subtype /Image /Width 1 /Height 1 /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /JPXDecode /Length " + image.Length + " >>\nstream\n");
        output.Write(image, 0, image.Length);
        WriteAscii(output, "\nendstream\nendobj\ntrailer\n<< /Root 1 0 R /Size 11 >>\n%%EOF\n");
        return output.ToArray();
    }

    private static byte[] CreateRawImagePdf(
        string content,
        string? graphicsStateEntries = null,
        string? pageEntries = null,
        bool imageMask = false,
        string? secondGraphicsStateEntries = null,
        byte[]? imageBytes = null,
        string? imageDefinition = null,
        string mediaBox = "[0 0 160 160]",
        int imageHeight = 1) {
        byte[] contentBytes = System.Text.Encoding.ASCII.GetBytes(content);
        byte[] resolvedImageBytes = imageBytes ?? (imageMask ? new byte[] { 0x80 } : new byte[] { 255, 0, 0 });
        using var output = new MemoryStream();
        WriteAscii(output, "%PDF-1.7\n");
        WriteAscii(output, "1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n");
        WriteAscii(output, "2 0 obj\n<< /Type /Pages /Count 1 /Kids [3 0 R] >>\nendobj\n");
        string graphicsResources = graphicsStateEntries == null
            ? string.Empty
            : " /ExtGState << /GS1 6 0 R" +
              (secondGraphicsStateEntries == null ? string.Empty : " /GS2 7 0 R") +
              " >>";
        WriteAscii(output, "3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox " + mediaBox + " " + pageEntries + " /Resources << /XObject << /Im1 5 0 R >>" + graphicsResources + " >> /Contents 4 0 R >>\nendobj\n");
        WriteAscii(output, "4 0 obj\n<< /Length " + contentBytes.Length + " >>\nstream\n");
        output.Write(contentBytes, 0, contentBytes.Length);
        WriteAscii(output, "endstream\nendobj\n");
        string resolvedImageDefinition = imageDefinition ?? (imageMask
            ? "/ImageMask true /BitsPerComponent 1"
            : "/ColorSpace /DeviceRGB /BitsPerComponent 8");
        WriteAscii(output, "5 0 obj\n<< /Type /XObject /Subtype /Image /Width 1 /Height " + imageHeight + " " + resolvedImageDefinition + " /Length " + resolvedImageBytes.Length.ToString(System.Globalization.CultureInfo.InvariantCulture) + " >>\nstream\n");
        output.Write(resolvedImageBytes, 0, resolvedImageBytes.Length);
        WriteAscii(output, "\nendstream\nendobj\n");
        if (graphicsStateEntries != null) {
            WriteAscii(output, "6 0 obj\n<< /Type /ExtGState " + graphicsStateEntries + " >>\nendobj\n");
        }
        if (secondGraphicsStateEntries != null) {
            WriteAscii(output, "7 0 obj\n<< /Type /ExtGState " + secondGraphicsStateEntries + " >>\nendobj\n");
        }
        string objectCount = secondGraphicsStateEntries != null ? "8" : graphicsStateEntries == null ? "6" : "7";
        WriteAscii(output, "trailer\n<< /Root 1 0 R /Size " + objectCount + " >>\n%%EOF\n");
        return output.ToArray();
    }

    private static byte[] CreateRawTextPdf(
        string content,
        string? pageEntries = null,
        string mediaBox = "[0 0 160 160]") {
        byte[] contentBytes = System.Text.Encoding.ASCII.GetBytes(content);
        using var output = new MemoryStream();
        WriteAscii(output, "%PDF-1.7\n");
        WriteAscii(output, "1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n");
        WriteAscii(output, "2 0 obj\n<< /Type /Pages /Count 1 /Kids [3 0 R] >>\nendobj\n");
        WriteAscii(output, "3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox " + mediaBox + " " + pageEntries + " /Resources << /Font << /F1 5 0 R >> >> /Contents 4 0 R >>\nendobj\n");
        WriteAscii(output, "4 0 obj\n<< /Length " + contentBytes.Length + " >>\nstream\n");
        output.Write(contentBytes, 0, contentBytes.Length);
        WriteAscii(output, "endstream\nendobj\n");
        WriteAscii(output, "5 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>\nendobj\n");
        WriteAscii(output, "trailer\n<< /Root 1 0 R /Size 6 >>\n%%EOF\n");
        return output.ToArray();
    }

    private static byte[] CreateTextClippedRawImagePdf() {
        const string content = "BT /F1 140 Tf 7 Tr 10 20 Td (M) Tj ET q 40 0 0 40 30 30 cm /Im1 Do Q\n";
        byte[] contentBytes = System.Text.Encoding.ASCII.GetBytes(content);
        byte[] imageBytes = { 255, 0, 0 };
        using var output = new MemoryStream();
        WriteAscii(output, "%PDF-1.7\n");
        WriteAscii(output, "1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n");
        WriteAscii(output, "2 0 obj\n<< /Type /Pages /Count 1 /Kids [3 0 R] >>\nendobj\n");
        WriteAscii(output, "3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 160 160] /Resources << /XObject << /Im1 5 0 R >> /Font << /F1 6 0 R >> >> /Contents 4 0 R >>\nendobj\n");
        WriteAscii(output, "4 0 obj\n<< /Length " + contentBytes.Length + " >>\nstream\n");
        output.Write(contentBytes, 0, contentBytes.Length);
        WriteAscii(output, "endstream\nendobj\n");
        WriteAscii(output, "5 0 obj\n<< /Type /XObject /Subtype /Image /Width 1 /Height 1 /ColorSpace /DeviceRGB /BitsPerComponent 8 /Length 3 >>\nstream\n");
        output.Write(imageBytes, 0, imageBytes.Length);
        WriteAscii(output, "\nendstream\nendobj\n");
        WriteAscii(output, "6 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>\nendobj\n");
        WriteAscii(output, "trailer\n<< /Root 1 0 R /Size 7 >>\n%%EOF\n");
        return output.ToArray();
    }

    private static byte[] CreateTwoRawImagePdf(string content) {
        byte[] contentBytes = System.Text.Encoding.ASCII.GetBytes(content);
        using var output = new MemoryStream();
        WriteAscii(output, "%PDF-1.7\n");
        WriteAscii(output, "1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n");
        WriteAscii(output, "2 0 obj\n<< /Type /Pages /Count 1 /Kids [3 0 R] >>\nendobj\n");
        WriteAscii(output, "3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 160 160] /Resources << /XObject << /Im1 5 0 R /Im2 6 0 R >> >> /Contents 4 0 R >>\nendobj\n");
        WriteAscii(output, "4 0 obj\n<< /Length " + contentBytes.Length + " >>\nstream\n");
        output.Write(contentBytes, 0, contentBytes.Length);
        WriteAscii(output, "endstream\nendobj\n");
        WriteAscii(output, "5 0 obj\n<< /Type /XObject /Subtype /Image /Width 1 /Height 1 /ColorSpace /DeviceRGB /BitsPerComponent 8 /Length 3 >>\nstream\n");
        output.Write(new byte[] { 255, 0, 0 }, 0, 3);
        WriteAscii(output, "\nendstream\nendobj\n");
        WriteAscii(output, "6 0 obj\n<< /Type /XObject /Subtype /Image /Width 1 /Height 1 /ColorSpace /DeviceRGB /BitsPerComponent 8 /Length 3 >>\nstream\n");
        output.Write(new byte[] { 0, 0, 255 }, 0, 3);
        WriteAscii(output, "\nendstream\nendobj\n");
        WriteAscii(output, "trailer\n<< /Root 1 0 R /Size 7 >>\n%%EOF\n");
        return output.ToArray();
    }

    private static void WriteAscii(Stream output, string value) {
        byte[] bytes = System.Text.Encoding.ASCII.GetBytes(value);
        output.Write(bytes, 0, bytes.Length);
    }
}
