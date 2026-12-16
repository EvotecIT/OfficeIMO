using System.Text;
using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests {
    public sealed class RasterImageEntryPointContracts : IDisposable {
        private readonly string _directory = Path.Combine(Path.GetTempPath(), "officeimo-raster-" + Guid.NewGuid().ToString("N"));

        public RasterImageEntryPointContracts() => Directory.CreateDirectory(_directory);

        public void Dispose() {
            if (Directory.Exists(_directory)) Directory.Delete(_directory, recursive: true);
        }

        private static OfficeRasterImage CreateSample() {
            var image = new OfficeRasterImage(3, 2, OfficeColor.FromRgba(10, 20, 30, 255));
            image.SetPixel(1, 0, OfficeColor.FromRgba(200, 100, 50, 128));
            image.SetPixel(2, 1, OfficeColor.FromRgba(0, 255, 0, 0));
            return image;
        }

        [Fact]
        public void LoadFromPathStreamAndBytesReturnsTheSamePixels() {
            OfficeRasterImage source = CreateSample();
            byte[] png = source.ToBytes(OfficeImageExportFormat.Png);
            string path = Path.Combine(_directory, "sample.png");
            File.WriteAllBytes(path, png);
            using var stream = new MemoryStream(png);

            foreach (OfficeRasterImage loaded in new[] { OfficeRasterImage.Load(path), OfficeRasterImage.Load(stream), OfficeRasterImage.Load(png) }) {
                Assert.Equal(OfficePixelFormat.Rgba32, loaded.PixelFormat);
                Assert.Equal(OfficeImageFormat.Png, loaded.DecodeInfo!.Format);
                Assert.Equal(source.GetPixels(), loaded.GetPixels());
            }
            Assert.True(stream.CanRead);
        }

        [Fact]
        public void PixelSpansCopyAndWriteRgba32Rows() {
            OfficeRasterImage image = CreateSample();
            var copy = new byte[image.RowLength * image.Height];
            image.CopyPixels(copy);
            Assert.Equal(image.GetPixels(), copy);
            Assert.Throws<ArgumentException>(() => image.CopyPixels(new byte[copy.Length - 1]));

            Span<byte> row = image.GetPixelRow(1);
            Assert.Equal(image.RowLength, row.Length);
            row[0] = 255; row[1] = 0; row[2] = 0; row[3] = 255;
            Assert.Equal(OfficeColor.FromRgba(255, 0, 0, 255), image.GetPixel(0, 1));
        }

        [Theory]
        [InlineData("out.png", OfficeImageFormat.Png)]
        [InlineData("out.JPG", OfficeImageFormat.Jpeg)]
        [InlineData("out.jpeg", OfficeImageFormat.Jpeg)]
        [InlineData("out.tif", OfficeImageFormat.Tiff)]
        [InlineData("out.webp", OfficeImageFormat.Webp)]
        [InlineData("out.bmp", OfficeImageFormat.Bmp)]
        public void SaveChoosesTheFormatFromTheExtension(string fileName, OfficeImageFormat expected) {
            string path = Path.Combine(_directory, fileName);
            CreateSample().Save(path);
            Assert.Equal(expected, OfficeRasterImage.Load(path).DecodeInfo!.Format);
        }

        [Theory]
        [InlineData("out.svg")]
        [InlineData("out.unknown")]
        [InlineData("out")]
        public void SaveRejectsPathsWithoutARasterEncoder(string fileName) {
            string path = Path.Combine(_directory, fileName);
            Assert.Throws<NotSupportedException>(() => CreateSample().Save(path));
            Assert.False(File.Exists(path));
        }

        [Fact]
        public void UnsupportedOutputFormatsThrowNotSupported() {
            OfficeRasterImage image = CreateSample();
            Assert.Throws<NotSupportedException>(() => image.ToBytes(OfficeImageExportFormat.Svg));
            using var stream = new MemoryStream();
            Assert.Throws<NotSupportedException>(() => image.Save(stream, OfficeImageExportFormat.Svg));
            Assert.Equal(0, stream.Length);
            var frames = new OfficeRasterFrames(new[] { new OfficeRasterFrame(image), new OfficeRasterFrame(image) });
            Assert.Throws<NotSupportedException>(() => frames.ToBytes(OfficeImageExportFormat.Png));
        }

        [Fact]
        public void LosslessRoundTripKeepsEveryChannel() {
            OfficeRasterImage source = CreateSample();
            foreach (OfficeImageExportFormat format in new[] { OfficeImageExportFormat.Png, OfficeImageExportFormat.Tiff }) {
                Assert.Equal(source.GetPixels(), OfficeRasterImage.Load(source.ToBytes(format)).GetPixels());
            }
        }

        [Fact]
        public async Task AsyncLoadAndSaveMatchTheSynchronousPath() {
            OfficeRasterImage source = CreateSample();
            string path = Path.Combine(_directory, "async.png");
            await source.SaveAsync(path);
            OfficeRasterImage fromFile = await OfficeRasterImage.LoadAsync(path);
            using var stream = new MemoryStream();
            await fromFile.SaveAsync(stream, OfficeImageExportFormat.Png);
            stream.Position = 0;
            OfficeRasterImage fromStream = await OfficeRasterImage.LoadAsync(stream);
            Assert.Equal(source.GetPixels(), fromStream.GetPixels());
        }

        [Fact]
        public async Task CanceledTokensStopLoadProcessAndSaveWithoutWritingFiles() {
            OfficeRasterImage image = CreateSample();
            byte[] png = image.ToBytes(OfficeImageExportFormat.Png);
            using var canceled = new CancellationTokenSource();
            canceled.Cancel();
            string path = Path.Combine(_directory, "canceled.png");

            Assert.ThrowsAny<OperationCanceledException>(() => OfficeRasterImage.Load(png, cancellationToken: canceled.Token));
            Assert.ThrowsAny<OperationCanceledException>(() => image.Resize(6, 4, cancellationToken: canceled.Token));
            Assert.ThrowsAny<OperationCanceledException>(() => image.Save(path, cancellationToken: canceled.Token));
            await Assert.ThrowsAnyAsync<OperationCanceledException>(() => image.SaveAsync(path, cancellationToken: canceled.Token));
            Assert.False(File.Exists(path));
        }

        [Fact]
        public void ResizeStretchesByDefaultAndKeepsAspectForZero() {
            var image = new OfficeRasterImage(40, 20, OfficeColor.Blue);
            OfficeRasterImage stretched = image.Resize(10, 10);
            Assert.Equal((10, 10), (stretched.Width, stretched.Height));
            OfficeRasterImage proportional = image.Resize(10, 0);
            Assert.Equal((10, 5), (proportional.Width, proportional.Height));
            OfficeRasterImage contained = image.Resize(10, 10, new OfficeRasterResizeOptions { Fit = OfficeImageFit.Contain });
            Assert.Equal((10, 5), (contained.Width, contained.Height));
            Assert.Throws<ArgumentException>(() => image.Resize(0, 0));
            Assert.Equal((40, 20), (image.Width, image.Height));
        }

        [Fact]
        public void LoadedMetadataTravelsThroughProcessingAndIsWrittenOnlyWhenRequested() {
            byte[] xmp = Encoding.UTF8.GetBytes("<x:xmpmeta xmlns:x=\"adobe:ns:meta/\"/>");
            byte[] jpeg = CreateSample().ToBytes(OfficeImageExportFormat.Jpeg,
                new OfficeRasterEncodingOptions { Metadata = new OfficeImageMetadata { XmpProfile = xmp } });

            OfficeRasterImage loaded = OfficeRasterImage.Load(jpeg);
            Assert.Equal(xmp, loaded.Metadata!.XmpProfile);
            OfficeRasterImage processed = loaded.Resize(6, 4).Apply(OfficeRasterFilter.Grayscale());
            Assert.Equal(xmp, processed.Metadata!.XmpProfile);

            Assert.Null(OfficeRasterImage.Load(processed.ToBytes(OfficeImageExportFormat.Jpeg)).Metadata?.XmpProfile);
            byte[] kept = processed.ToBytes(OfficeImageExportFormat.Jpeg, new OfficeRasterEncodingOptions { Metadata = processed.Metadata });
            Assert.Equal(xmp, OfficeRasterImage.Load(kept).Metadata!.XmpProfile);
        }

        [Fact]
        public void FramesSaveAndLoadMultiPageTiff() {
            var pages = new OfficeRasterFrames(new[] {
                new OfficeRasterFrame(new OfficeRasterImage(2, 2, OfficeColor.Red)),
                new OfficeRasterFrame(new OfficeRasterImage(3, 1, OfficeColor.Blue))
            });
            string path = Path.Combine(_directory, "pages.tiff");
            pages.Save(path);

            OfficeRasterFrames loaded = OfficeRasterFrames.Load(path);
            Assert.Equal(2, loaded.Count);
            Assert.Equal((3, 1), (loaded[1].Image.Width, loaded[1].Image.Height));
            Assert.Equal(OfficeColor.Blue, loaded[1].Image.GetPixel(0, 0));
            Assert.Equal(2, OfficeRasterImage.Inspect(path).Count);
        }
    }
}
