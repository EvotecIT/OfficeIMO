using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public class PdfDocumentImageOptimizationTests {
    [Fact]
    public void RecompressionUsesGroup4WhenItSavesSpaceWithoutChangingBilevelPixels() {
        const int width = 513, height = 192, stride = (width + 7) / 8 + 1;
        var rows = new byte[height * stride];
        var random = new Random(41);
        var edges = Enumerable.Range(0, 16).Select(index => 32 * index + 12).ToArray();
        for (int y = 0; y < height; y++) {
            for (int i = 0; i < edges.Length; i++) {
                int center = i * 32 + 12;
                edges[i] = Math.Max(center - 9, Math.Min(center + 9, edges[i] + random.Next(-1, 2)));
            }
            for (int x = 0; x < width; x++) {
                if (x >= edges[Math.Min(edges.Length - 1, x / 32)])
                    rows[y * stride + 1 + x / 8] |= (byte)(128 >> (x % 8));
            }
        }
        byte[] png = PdfPngTestImages.CreatePngWithScanlines(width, height, 1, 0, rows);
        byte[] original = PdfDocument.Create().Image(png, 256, 96).ToBytes();
        byte[] pdf = PdfDocument.Create(new PdfCreateOptions {
            ImageOptimization = new() { Enabled = true, Mode = OfficeImageOptimizationMode.Recompress }
        }).Image(png, 256, 96).ToBytes();

        Assert.True(pdf.Length < original.Length);
        Assert.Contains("/CCITTFaxDecode", System.Text.Encoding.ASCII.GetString(pdf), StringComparison.Ordinal);
        Assert.True(OfficePngReader.TryDecode(png, out var expected));
        Assert.True(OfficePngReader.TryDecode(Assert.Single(PdfImageExtractor.ExtractImages(pdf)).Bytes, out var actual));
        Assert.Equal(expected!.GetPixels(), actual!.GetPixels());

        byte[] repeated = PdfDocument.Create(new PdfCreateOptions {
            ImageOptimization = new() { Enabled = true, Mode = OfficeImageOptimizationMode.Recompress }
        }).Image(png, 256, 96).Image((byte[])png.Clone(), 128, 48).ToBytes();
        Assert.Equal(2, PdfPageImageRenderer.RenderPage(repeated).Images.Count);
        Assert.Single(PdfImageExtractor.ExtractImages(repeated));
        Assert.Equal(2, System.Text.Encoding.ASCII.GetString(repeated).Split(new[] { "/CCITTFaxDecode" }, StringSplitOptions.None).Length);
    }

    [Theory]
    [InlineData(OfficeImageMetadataPolicy.Strip, false)]
    [InlineData(OfficeImageMetadataPolicy.Strip, true)]
    [InlineData(OfficeImageMetadataPolicy.SelectiveCopy, false)]
    [InlineData(OfficeImageMetadataPolicy.SelectiveCopy, true)]
    public void ImageOptimizationAppliesMetadataPolicyWithoutPixelReduction(OfficeImageMetadataPolicy policy, bool allowLoss) {
        const string marker = "Image optimization private metadata";
        byte[] jpeg = OfficeJpegCodec.Encode(new OfficeRasterImage(40, 20), new OfficeJpegEncodeOptions {
            Metadata = new OfficeJpegMetadata(xmp: System.Text.Encoding.UTF8.GetBytes(marker))
        });
        var report = new PdfConversionReport();
        byte[] pdf = PdfDocument.Create(new PdfCreateOptions {
            ImageOptimization = new() {
                Enabled = true, TargetDpi = 144, MetadataPolicy = policy,
                MetadataSelection = OfficeImageMetadataKinds.None, AllowMetadataLoss = allowLoss
            }
        }.ReportDiagnosticsTo(report)).Image(jpeg, 72, 36).ToBytes(options:new global::OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });
        var image = Assert.Single(PdfImageExtractor.ExtractImages(pdf));
        Assert.Equal(40, image.Width);
        Assert.Equal(20, image.Height);
        if (allowLoss) {
            Assert.DoesNotContain(marker, System.Text.Encoding.UTF8.GetString(image.Bytes));
            var warning = Assert.Single(report.Warnings, item => item.Code == "image-optimization-metadata-removed");
            Assert.Equal(OfficeDiagnosticSeverity.Warning, warning.Severity);
            Assert.Contains("Xmp", warning.Message);
        } else {
            Assert.Equal(jpeg, image.Bytes);
            Assert.Contains(report.Warnings, item => item.Code == "image-optimization-metadata-loss");
            Assert.DoesNotContain(report.Warnings, item => item.Code == "image-optimization-metadata-removed");
        }
    }

    [Theory]
    [InlineData(false, 144, 72)]
    [InlineData(true, 144, 72)]
    public void ImageOptimizationCoversBothStretchedAndCroppedSourceAxes(bool crop, int width, int height) {
        var options = new PdfCreateOptions { ImageOptimization = new() { Enabled = true, TargetDpi = 72, KeepOriginalWhenNotSmaller = false } };
        var document = PdfDocument.Create(options);
        document.Canvas(canvas => canvas.Image(CreateJpeg(400, 200), global::OfficeIMO.OfficeLength.Points(40), global::OfficeIMO.OfficeLength.Points(50), global::OfficeIMO.OfficeLength.Points(72), global::OfficeIMO.OfficeLength.Points(crop ? 36 : 72),
            new PdfImageStyle { Fit = OfficeImageFit.Stretch, Crop = crop ? new OfficeImageSourceCrop(0.5, 0, 0, 0) : OfficeImageSourceCrop.None }));
        var image = Assert.Single(PdfImageExtractor.ExtractImages(document.ToBytes()));
        Assert.Equal(width, image.Width);
        Assert.Equal(height, image.Height);
    }
    [Fact]
    public void ImageOptimization_RecompressesJpegWithoutReducingPixels() {
        byte[] jpeg = CreateJpeg(400, 200);
        byte[] pdf = PdfDocument.Create(new PdfCreateOptions {
            ImageOptimization = new PdfImageOptimizationOptions {
                Enabled = true, Mode = OfficeImageOptimizationMode.Recompress,
                TargetDpi = 72, JpegQuality = 35
            }
        }).Image(jpeg, 72, 36).ToBytes();
        PdfExtractedImage image = Assert.Single(PdfImageExtractor.ExtractImages(pdf));
        Assert.Equal(400, image.Width);
        Assert.Equal(200, image.Height);
        Assert.True(image.Bytes.Length < jpeg.Length);
    }

    [Fact]
    public void ImageOptimization_DownsamplesToLaidOutPlacementResolution() {
        byte[] jpeg = CreateJpeg(400, 200);
        var options = new PdfCreateOptions {
            ImageOptimization = new PdfImageOptimizationOptions {
                Enabled = true,
                TargetDpi = 72,
                KeepOriginalWhenNotSmaller = false,
                JpegQuality = 80
            }
        };

        byte[] pdf = PdfDocument.Create(options)
            .Image(jpeg, 72, 36)
            .Image(jpeg, 72, 36)
            .ToBytes();

        PdfExtractedImage image = Assert.Single(PdfImageExtractor.ExtractImages(pdf));
        Assert.Equal(72, image.Width);
        Assert.Equal(36, image.Height);
        Assert.Equal("DCTDecode", image.Filter);
        Assert.True(image.Bytes.Length < jpeg.Length);
    }

    [Fact]
    public void ImageOptimization_IsDisabledByDefault() {
        byte[] jpeg = CreateJpeg(400, 200);

        byte[] pdf = PdfDocument.Create()
            .Image(jpeg, 72, 36)
            .ToBytes();

        PdfExtractedImage image = Assert.Single(PdfImageExtractor.ExtractImages(pdf));
        Assert.Equal(400, image.Width);
        Assert.Equal(200, image.Height);
        Assert.Equal(jpeg, image.Bytes);
    }

    [Fact]
    public void ImageOptimization_ConfiguredAfterExplicitPageAppliesAtWriteTime() {
        byte[] jpeg = CreateJpeg(400, 200);
        PdfDocument document = PdfDocument.Create(_ => { });
        document.Compose(compose => compose.Page(page => page
            .Content(content => content.Item(item => item.Image(jpeg, global::OfficeIMO.OfficeLength.Points(72), global::OfficeIMO.OfficeLength.Points(36))))));
        document.Compose(compose => compose.Settings(settings => settings.ImageOptimization = new PdfImageOptimizationOptions {
            Enabled = true,
            TargetDpi = 72,
            KeepOriginalWhenNotSmaller = false,
            JpegQuality = 80
        }));

        PdfExtractedImage image = Assert.Single(PdfImageExtractor.ExtractImages(document.ToBytes()));

        Assert.Equal(72, image.Width);
        Assert.Equal(36, image.Height);
        Assert.True(image.Bytes.Length < jpeg.Length);
    }

    [Fact]
    public void ImageOptimizationOptions_AreSnapshottedAndCloned() {
        var policy = new PdfImageOptimizationOptions {
            Enabled = true,
            TargetDpi = 180,
            DownsampleThreshold = 1.25,
            JpegQuality = 78,
            ResamplingMode = OfficeRasterResamplingMode.NearestNeighbor,
            KeepOriginalWhenNotSmaller = false
        };
        var options = new PdfCreateOptions { ImageOptimization = policy };

        policy.TargetDpi = 300;
        PdfImageOptimizationOptions readback = options.ImageOptimization!;
        readback.JpegQuality = 40;
        PdfCreateOptions clone = options.Clone();

        Assert.Equal(180, options.ImageOptimization!.TargetDpi);
        Assert.Equal(78, options.ImageOptimization!.JpegQuality);
        Assert.Equal(1.25, clone.ImageOptimization!.DownsampleThreshold);
        Assert.Equal(OfficeRasterResamplingMode.NearestNeighbor, clone.ImageOptimization.ResamplingMode);
        Assert.False(clone.ImageOptimization.KeepOriginalWhenNotSmaller);
        Assert.Throws<ArgumentOutOfRangeException>(() => new PdfCreateOptions {
            ImageOptimization = new() { MetadataPolicy = (OfficeImageMetadataPolicy)99 }
        });
    }

    [Theory]
    [InlineData(13, false, 0)]
    [InlineData(16, false, 1)]
    [InlineData(16, true, 1)]
    public void AToneMappedHdrPictureIsReportedAndDoesNotStopADefaultSave(byte transfer, bool insideSvg, int expected) {
        byte[] avif = OfficeRasterImageEncoder.Encode(new OfficeRasterImage(16, 16, OfficeColor.Red), OfficeImageExportFormat.Avif);
        int nclx = 0;
        while (avif[nclx] != 'n' || avif[nclx + 1] != 'c' || avif[nclx + 2] != 'l' || avif[nclx + 3] != 'x') nclx++;
        avif[nclx + 7] = transfer;
        var report = new PdfConversionReport();
        PdfDocument.Create(new PdfCreateOptions().ReportDiagnosticsTo(report))
            .Image(insideSvg ? System.Text.Encoding.UTF8.GetBytes(
                "<svg xmlns=\"http://www.w3.org/2000/svg\" width=\"40\" height=\"40\"><image width=\"40\" height=\"40\" href=\"data:image/avif;base64," +
                Convert.ToBase64String(avif) + "\"/></svg>") : avif, 40, 40).ToBytes(new PdfSaveOptions { LossPolicy = insideSvg ? OfficeLossPolicy.Report : OfficeLossPolicy.Fail });
        Assert.Equal(expected, report.Warnings.Count(warning =>
            warning.Code == OfficeDiagnosticCodes.ContentApproximated && warning.Message.Contains("HDR")));
        // Drawing the SVG as pixels is a loss of its own.
        Assert.Equal(insideSvg, report.HasLoss);
    }

    private static byte[] CreateJpeg(int width, int height) {
        var image = new OfficeRasterImage(width, height);
        for (int y = 0; y < height; y++) {
            for (int x = 0; x < width; x++) {
                image.SetPixel(
                    x,
                    y,
                    OfficeColor.FromRgb(
                        (byte)(x % 256),
                        (byte)(y % 256),
                        (byte)((x + y) % 256)));
            }
        }

        return OfficeJpegCodec.Encode(image, new OfficeJpegEncodeOptions {
            Quality = 92,
            Subsampling = OfficeJpegSubsampling.Y444
        });
    }
}
