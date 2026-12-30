using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfImageDocumentTests {
    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public async Task ImageConversionSavesReportCompletedPagesAndKeepCallerStreamsOpen(bool fileSources, bool asynchronous) {
        string directory = Directory.CreateDirectory(System.IO.Path.Combine(System.IO.Path.GetTempPath(), "officeimo-image-conversion-" + Guid.NewGuid().ToString("N"))).FullName;
        try {
            string input = System.IO.Path.Combine(directory, "image.png");
            byte[] png = PdfPngTestImages.CreateRgbPng(24, 12);
            File.WriteAllBytes(input, png);
            using var destination = new MemoryStream();
            var options = new ImagePdfExportOptions { LossPolicy = OfficeLossPolicy.Fail };
            OfficeConversionReport report;
            if (fileSources) {
                string[] paths = { input };
                report = asynchronous ? await paths.SaveAsPdfAsync(destination, options) : paths.SaveAsPdf(destination, options);
            } else {
                PdfImageDocumentSource[] images = { new(png, "image.png") };
                report = asynchronous ? await images.SaveAsPdfAsync(destination, options) : images.SaveAsPdf(destination, options);
            }
            Assert.Equal("Pdf", report.Target);
            Assert.Equal(1, report.ItemsWritten);
            Assert.False(report.HasLoss);
            Assert.True(destination.CanWrite);
            using var reopened = PdfDocument.Load(new MemoryStream(destination.ToArray()));
            Assert.Single(reopened.Pages);
            Assert.Equal(png, Assert.Single(reopened.Images.Extract()).Bytes);
        } finally { Directory.Delete(directory, recursive: true); }
    }

    [Theory]
    [InlineData(-1D, 14400D, "Margin")]
    [InlineData(0D, 0D, "MaxPageDimension")]
    [InlineData(0D, -1D, "MaxPageDimension")]
    public void ImageImportRejectsInvalidPhysicalGeometryBeforeDecoding(double margin, double maximum, string parameter) {
        IEnumerable<PdfImageDocumentSource> images = new[] { new PdfImageDocumentSource(new byte[] { 1 }) };
        var options = new ImagePdfExportOptions {
            Margin = OfficeIMO.OfficeLength.Points(margin), MaxPageDimension = OfficeIMO.OfficeLength.Points(maximum)
        };
        var failure = Assert.Throws<ArgumentOutOfRangeException>(() => images.ToPdf(options));
        Assert.Equal(parameter, failure.ParamName);
    }

    [Fact]
    public void OrientedTiffIsCheckedAgainstSourcePixelLimitBeforeNormalization() {
        byte[] tiff = OfficeRasterImageEncoder.Encode(
            new OfficeRasterImage(2, 1, OfficeColor.Red), OfficeImageExportFormat.Tiff);
        Assert.Equal((byte)'I', tiff[0]);
        int ifd = BitConverter.ToInt32(tiff, 4);
        int entries = BitConverter.ToUInt16(tiff, ifd);
        int widthEntry = -1;
        int heightEntry = -1;
        int orientationEntry = -1;
        for (int index = 0; index < entries; index++) {
            int entry = ifd + 2 + index * 12;
            switch (BitConverter.ToUInt16(tiff, entry)) {
                case 256: widthEntry = entry; break;
                case 257: heightEntry = entry; break;
                case 274: orientationEntry = entry; break;
            }
        }
        Assert.True(widthEntry >= 0 && heightEntry >= 0 && orientationEntry >= 0);
        BitConverter.GetBytes((ushort)6).CopyTo(tiff, orientationEntry + 8);
        Assert.Equal(OfficeImageOrientation.Rotate90Clockwise,
            ReadOrientation(tiff));
        Assert.Equal(OfficeImageFormat.Png,
            PdfDocument.PrepareImageDocumentSource(tiff, default).Info.Format);

        BitConverter.GetBytes(8000).CopyTo(tiff, widthEntry + 8);
        BitConverter.GetBytes(8000).CopyTo(tiff, heightEntry + 8);
        Assert.True(OfficeImageReader.TryIdentify(tiff, null, out OfficeImageInfo identified));
        Assert.Equal(64_000_000L, (long)identified.Width * identified.Height);
        NotSupportedException exception = Assert.Throws<NotSupportedException>(() =>
            PdfDocument.PrepareImageDocumentSource(tiff, default));
        Assert.Contains("50000000", exception.Message);

        static OfficeImageOrientation ReadOrientation(byte[] image) {
            Assert.True(OfficeImageOrientationNormalizer.TryRead(image, out OfficeImageOrientation orientation));
            return orientation;
        }
    }

    [Fact]
    public void CreateFromImagesPreservesCallerOrderAndUsesImagePhysicalSize() {
        byte[] first = PdfPngTestImages.CreateRgbPng(96, 48);
        byte[] second = PdfPngTestImages.CreateRgbPng(48, 96);

        PdfDocument document = ((System.Collections.Generic.IEnumerable<PdfImageDocumentSource>)[
            new PdfImageDocumentSource(first, "wide.png"),
            new PdfImageDocumentSource(second, "tall.png")
        ]).ToPdf();

        PdfDocumentInfo info = document.Inspect();
        Assert.Equal(2, info.PageCount);
        Assert.Equal(72D, info.Pages[0].Width, 2);
        Assert.Equal(36D, info.Pages[0].Height, 2);
        Assert.Equal(36D, info.Pages[1].Width, 2);
        Assert.Equal(72D, info.Pages[1].Height, 2);
    }

    [Fact]
    public void CreateFromImagesUsesPerAxisDpiForNaturalPageAndPlacement() {
        var raster = new OfficeRasterImage(72, 72);
        byte[] image = OfficePngWriter.Encode(raster, new OfficePngEncodeOptions {
            DpiX = 72D,
            DpiY = 144D
        });

        PdfDocument document = ((System.Collections.Generic.IEnumerable<PdfImageDocumentSource>)[
            new PdfImageDocumentSource(image, "non-square-dpi.png")
        ]).ToPdf();

        PdfPageInfo page = Assert.Single(document.Inspect().Pages);
        PdfImagePlacement placement = Assert.Single(document.Images.GetPlacements());
        Assert.InRange(page.Width, 71.99D, 72.01D);
        Assert.InRange(page.Height, 35.99D, 36.01D);
        Assert.InRange(placement.Width, 71.99D, 72.01D);
        Assert.InRange(placement.Height, 35.99D, 36.01D);
        Assert.InRange(placement.X, -0.01D, 0.01D);
    }

    [Fact]
    public void CreateFromImagesCanFitToAutoOrientedFixedPaper() {
        byte[] image = PdfPngTestImages.CreateRgbPng(96, 48);

        PdfDocument document = ((System.Collections.Generic.IEnumerable<PdfImageDocumentSource>)[new PdfImageDocumentSource(image, "landscape.png")]).ToPdf(
            new ImagePdfExportOptions {
                FixedPageSize = OfficePageSizes.A4,
                AutoOrientPage = true,
                Margin = OfficeIMO.OfficeLength.Points(24D),
                Fit = OfficeImageFit.Contain
            });

        PdfDocumentInfo info = document.Inspect();
        Assert.Single(info.Pages);
        Assert.Equal(OfficePageSizes.A4.Height.ToPoints(), info.Pages[0].Width, 2);
        Assert.Equal(OfficePageSizes.A4.Width.ToPoints(), info.Pages[0].Height, 2);
    }

    [Fact]
    public void CreateFromImagesUsesPhysicalDimensionsWhenAutoOrientingFixedPaper() {
        var raster = new OfficeRasterImage(72, 72);
        byte[] image = OfficePngWriter.Encode(raster, new OfficePngEncodeOptions {
            DpiX = 72D,
            DpiY = 144D
        });

        PdfDocument document = ((System.Collections.Generic.IEnumerable<PdfImageDocumentSource>)[new PdfImageDocumentSource(image, "non-square-dpi.png")]).ToPdf(
            new ImagePdfExportOptions {
                FixedPageSize = OfficePageSizes.A4,
                AutoOrientPage = true,
                Fit = OfficeImageFit.Contain
            });

        PdfPageInfo page = Assert.Single(document.Inspect().Pages);
        Assert.Equal(OfficePageSizes.A4.Height.ToPoints(), page.Width, 2);
        Assert.Equal(OfficePageSizes.A4.Width.ToPoints(), page.Height, 2);
    }

    [Theory]
    [InlineData(300D)]
    [InlineData(0.125D)]
    public void CreateFromImagesPreservesPhysicalMarginsIncludingLargeAndFractionalValues(double margin) {
        byte[] image = PdfPngTestImages.CreateRgbPng(96, 48);

        PdfDocument document = ((System.Collections.Generic.IEnumerable<PdfImageDocumentSource>)[new PdfImageDocumentSource(image, "large-margin.png")]).ToPdf(
            new ImagePdfExportOptions { Margin = OfficeIMO.OfficeLength.Points(margin) });

        PdfPageInfo page = Assert.Single(document.Inspect().Pages);
        Assert.Equal(72D + margin * 2D, page.Width, 2);
        Assert.Equal(36D + margin * 2D, page.Height, 2);
    }

    [Fact]
    public void CreateFromImagesAppliesEmbeddedJpegOrientationBeforeSizingAndDrawing() {
        var raster = new OfficeRasterImage(2, 1);
        raster.SetPixel(0, 0, OfficeColor.Red);
        raster.SetPixel(1, 0, OfficeColor.Blue);
        byte[] image = OfficeJpegCodec.Encode(raster, new OfficeJpegEncodeOptions {
            Quality = 100,
            Subsampling = OfficeJpegSubsampling.Y444,
            Metadata = new OfficeJpegMetadata(exif: CreateExifOrientation(6))
        });

        PdfDocument document = ((System.Collections.Generic.IEnumerable<PdfImageDocumentSource>)[new PdfImageDocumentSource(image, "phone-photo.jpg")]).ToPdf(
            new ImagePdfExportOptions {
                FixedPageSize = OfficePageSizes.A4,
                AutoOrientPage = true,
                Fit = OfficeImageFit.Contain
            });

        PdfDocumentInfo info = document.Inspect();
        Assert.Single(info.Pages);
        Assert.Equal(OfficePageSizes.A4.Width.ToPoints(), info.Pages[0].Width, 2);
        Assert.Equal(OfficePageSizes.A4.Height.ToPoints(), info.Pages[0].Height, 2);
        PdfExtractedImage extracted = Assert.Single(PdfImageExtractor.ExtractImages(document.ToBytes()));
        Assert.Equal(2, extracted.Width);
        Assert.Equal(1, extracted.Height);
        Assert.Equal(image, extracted.Bytes);
        PdfImagePlacement placement = Assert.Single(document.Images.GetPlacements());
        Assert.True(placement.Height > placement.Width);
        Assert.Equal(0D, placement.A, 3);
        Assert.Equal(0D, placement.D, 3);
    }

    [Fact]
    public void CreateFromImagesRejectsUnsupportedPayloadWithoutPublishingPartialDocument() {
        NotSupportedException exception = Assert.Throws<NotSupportedException>(() =>
            ((System.Collections.Generic.IEnumerable<PdfImageDocumentSource>)[
                new PdfImageDocumentSource(PdfPngTestImages.CreateRgbPng(10, 20, 30), "valid.png"),
                new PdfImageDocumentSource([1, 2, 3, 4], "invalid.bin")
            ]).ToPdf());

        Assert.Contains("image", exception.Message, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void CreateFromImagesHonorsCancellationWhileEnumeratingSources() {
        using var cancellation = new CancellationTokenSource();

        Assert.Throws<OperationCanceledException>(() =>
            (EnumerateSources(cancellation)).ToPdf(options: null,cancellation.Token));

        static IEnumerable<PdfImageDocumentSource> EnumerateSources(CancellationTokenSource cancellation) {
            yield return new PdfImageDocumentSource(PdfPngTestImages.CreateRgbPng(10, 20, 30), "first.png");
            cancellation.Cancel();
            yield return new PdfImageDocumentSource(PdfPngTestImages.CreateRgbPng(40, 50, 60), "second.png");
        }
    }

    [Fact]
    public void CreateFromImagePathsHonorsCancellationBeforeFileIo() {
        using var cancellation = new CancellationTokenSource();
        cancellation.Cancel();

        Assert.Throws<OperationCanceledException>(() =>
            (new[] { "missing-image.png" }).ToPdf(
                options: null,                cancellation.Token));
    }

    [Fact]
    public void ImageFileSourceAndImageDocumentRejectEncodedInputOverTheConfiguredBudget() {
        byte[] image = PdfPngTestImages.CreateRgbPng(25, 50, 75);
        string path = Path.Combine(Path.GetTempPath(), "officeimo-pdf-image-limit-" + Guid.NewGuid().ToString("N") + ".png");
        var options = new ImagePdfExportOptions { MaxEncodedImageBytes = image.Length - 1L };

        try {
            File.WriteAllBytes(path, image);
            Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => PdfImageDocumentSource.FromFile(path, options.MaxEncodedImageBytes));
            Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => (new[] { path }).ToPdf(options));
            Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => (new[] { new PdfImageDocumentSource(image, "in-memory.png") }).ToPdf(
options));
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void ImageFileSourceRejectsEmptyFilesAtCreation() {
        string path = Path.Combine(Path.GetTempPath(), "officeimo-pdf-empty-image-" + Guid.NewGuid().ToString("N") + ".png");
        try {
            File.WriteAllBytes(path, Array.Empty<byte>());
            Assert.Throws<ArgumentException>(() => PdfImageDocumentSource.FromFile(path));
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void ImageFileSourceAndDocumentCreationApplyTheirOwnBudgets() {
        byte[] image = PdfPngTestImages.CreateRgbPng(25, 50, 75);
        string path = Path.Combine(Path.GetTempPath(), "officeimo-pdf-image-source-budget-" + Guid.NewGuid().ToString("N") + ".png");
        try {
            File.WriteAllBytes(path, image);
            PdfImageDocumentSource source = PdfImageDocumentSource.FromFile(path, image.Length);

            Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => (new[] { source }).ToPdf(
                new ImagePdfExportOptions { MaxEncodedImageBytes = image.Length - 1L }));

            PdfDocument document = (new[] { source }).ToPdf(
                new ImagePdfExportOptions { MaxEncodedImageBytes = image.Length });
            Assert.Single(document.Inspect().Pages);
        } finally {
            File.Delete(path);
        }
    }

    private static byte[] CreateExifOrientation(ushort orientation) => [
        (byte)'I', (byte)'I', 0x2A, 0x00, 0x08, 0x00, 0x00, 0x00,
        0x01, 0x00,
        0x12, 0x01, 0x03, 0x00, 0x01, 0x00, 0x00, 0x00,
        (byte)orientation, (byte)(orientation >> 8), 0x00, 0x00,
        0x00, 0x00, 0x00, 0x00
    ];
}
