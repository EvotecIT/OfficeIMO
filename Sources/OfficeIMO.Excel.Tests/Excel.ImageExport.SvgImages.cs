using System.Text;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class ExcelSvgImageExportTests {
    private const string SupportedSvg = "<svg xmlns='http://www.w3.org/2000/svg' width='32' height='16'>"
        + "<rect width='16' height='16' fill='red'/><rect x='16' width='16' height='16' fill='blue'/></svg>";
    private const string UnsupportedSvg = "<svg xmlns='http://www.w3.org/2000/svg' width='32' height='16'>"
        + "<foreignObject width='32' height='16'><div xmlns='http://www.w3.org/1999/xhtml'>Label</div></foreignObject></svg>";

    [Fact]
    public void PersistedSupportedSvgRendersWithoutDecodeFallback() {
        using var stream = new MemoryStream();
        using (ExcelDocument document = ExcelDocument.Create(stream)) {
            AddImage(document, SupportedSvg);
            document.Save();
        }
        using ExcelDocument reloaded = ExcelDocument.Load(new MemoryStream(stream.ToArray()));

        OfficeImageExportResult result = reloaded.Sheets[0].Range("A1:A1").ToImage(
            new ExcelImageExportOptions { Format = OfficeImageExportFormat.Png, Gridlines = null });

        Assert.DoesNotContain(result.Diagnostics, d => d.Code == OfficeImageExportDiagnosticCodes.SourceImageDecodeFallback);
        Assert.True(OfficePngReader.TryDecode(result.Bytes, out OfficeRasterImage? image));
        Assert.Equal(OfficeColor.Red, image!.GetPixel(8, 8));
        Assert.Equal(OfficeColor.Blue, image.GetPixel(24, 8));
    }

    [Fact]
    public void UnsupportedSvgRetainsVisibleFallbackAndImageDiagnostic() {
        using ExcelDocument document = ExcelDocument.Create(new MemoryStream());
        AddImage(document, UnsupportedSvg);

        OfficeImageExportResult result = document.Sheets[0].Range("A1:A1").ToImage(
            new ExcelImageExportOptions { Format = OfficeImageExportFormat.Png, Gridlines = null });

        OfficeImageExportDiagnostic diagnostic = Assert.Single(result.Diagnostics,
            d => d.Code == OfficeImageExportDiagnosticCodes.SourceImageDecodeFallback);
        Assert.Equal("Svg!Probe", diagnostic.Source);
        Assert.True(OfficePngReader.TryDecode(result.Bytes, out OfficeRasterImage? image));
        Assert.NotEqual(OfficeColor.White, image!.GetPixel(8, 8));
    }

    [Fact]
    public void UnsupportedSvgCanUseCallerCodec() {
        using ExcelDocument document = ExcelDocument.Create(new MemoryStream());
        AddImage(document, UnsupportedSvg);
        var codec = new SolidCodec();

        OfficeImageExportResult result = document.Sheets[0].Range("A1:A1").ToImage(
            new ExcelImageExportOptions { Format = OfficeImageExportFormat.Png, Gridlines = null, ImageCodec = codec });

        Assert.Equal(1, codec.Calls);
        Assert.True(OfficePngReader.TryDecode(result.Bytes, out OfficeRasterImage? image));
        Assert.Equal(OfficeColor.Red, image!.GetPixel(8, 8));
        Assert.Contains(result.Diagnostics, d => d.Code == OfficeImageExportDiagnosticCodes.SourceImageDecodedByCallerCodec);
    }

    [Fact]
    public void SvgRasterizationSharesIntermediatePixelBudgetAcrossImages() {
        using ExcelDocument document = ExcelDocument.Create(new MemoryStream());
        AddImage(document, SupportedSvg);
        var options = new ExcelImageExportOptions { Gridlines = null, MaxRasterPixels = 1_500 };
        document.Sheets[0].Range("A1:A1").ToImage(options.WithFormat(OfficeImageExportFormat.Png));
        document.Sheets[0].AddImage(1, 1, Encoding.UTF8.GetBytes(SupportedSvg), new OfficeIMO.Excel.ExcelImageOptions {
            ContentType = "image/svg+xml",
            Width = OfficeIMO.OfficeLength.Pixels(32),
            Height = OfficeIMO.OfficeLength.Pixels(16),
            Name = "Second probe"
        });
        document.Sheets[0].AddImage(1, 1, Encoding.UTF8.GetBytes(SupportedSvg), new OfficeIMO.Excel.ExcelImageOptions {
            ContentType = "image/svg+xml",
            Width = OfficeIMO.OfficeLength.Pixels(32),
            Height = OfficeIMO.OfficeLength.Pixels(16),
            Name = "Third probe"
        });

        Assert.Throws<OfficeImageExportLimitException>(() => document.Sheets[0].Range("A1:A1")
            .ToImage(options.WithFormat(OfficeImageExportFormat.Png)));
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void CallerRasterCodecUsesSharedContainerInspection(bool validContainer) {
        // LibTIFF 4.7.2 independently encoded and decoded 16x16 RGB, LZMA compression,
        // outside managed support and used by the Core caller-codec contracts.
        // The JPEG fixture has a size header but no scan.
        byte[] bytes = validContainer
            ? Convert.FromBase64String("SUkqAFAAAAD9N3pYWgAAAP8S2UECAQMBACEBFnkgxO7gAv8ADV0Af4A8Fz4mR/wBtzwgAAAAAAAAASGABgAAAADtKJuoAAr8AgAAAAAAWVoKAAABAwABAAAAEAAAAAEBAwABAAAAEAAAAAIBAwADAAAAzgAAAAMBAwABAAAAbYgAAAYBAwABAAAAAgAAABEBBAABAAAACAAAABUBAwABAAAAAwAAABYBAwABAAAAEAAAABcBBAABAAAASAAAABwBAwABAAAAAQAAAAAAAAAIAAgACAA=")
            : new byte[] { 0xFF, 0xD8, 0xFF, 0xC0, 0, 17, 8, 0, 1, 0, 1, 3, 1, 17, 0, 2, 17, 0, 3, 17, 0, 0xFF, 0xD9 };
        using ExcelDocument document = ExcelDocument.Create(new MemoryStream());
        ExcelSheet sheet = document.AddSheet("Inspected");
        sheet.AddImage(1, 1, bytes, new OfficeIMO.Excel.ExcelImageOptions {
            ContentType = validContainer ? "image/tiff" : "image/jpeg",
            Width = OfficeIMO.OfficeLength.Pixels(16),
            Height = OfficeIMO.OfficeLength.Pixels(16),
            Name = "Probe"
        });
        var codec = new SolidCodec(16, 16);

        OfficeImageExportResult result = sheet.Range("A1:A1").ToImage(
            new ExcelImageExportOptions { Format = OfficeImageExportFormat.Png, Gridlines = null, ImageCodec = codec });

        Assert.Equal(validContainer ? 1 : 0, codec.Calls);
        Assert.True(OfficePngReader.TryDecode(result.Bytes, out OfficeRasterImage? image));
        Assert.Equal(validContainer ? OfficeColor.Red : OfficeColor.White, image!.GetPixel(8, 8));
        Assert.Contains(result.Diagnostics, d => d.Source == "Inspected!Probe" && d.Code == (validContainer
            ? OfficeImageExportDiagnosticCodes.SourceImageDecodedByCallerCodec
            : OfficeImageExportDiagnosticCodes.SourceImageDecodeOmitted));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void OversizedSourceImageReportsOmissionAndStrictPolicyRejectsIt(bool callerDecodedSvg) {
        using ExcelDocument document = ExcelDocument.Create(new MemoryStream());
        ExcelSheet sheet = document.AddSheet("Limited");
        byte[] bytes = callerDecodedSvg
            ? Encoding.UTF8.GetBytes(UnsupportedSvg)
            : OfficePngWriter.Encode(new OfficeRasterImage(64, 64, OfficeColor.Red));
        sheet.AddImage(1, 1, bytes, new OfficeIMO.Excel.ExcelImageOptions {
            ContentType = callerDecodedSvg ? "image/svg+xml" : "image/png",
            Width = OfficeIMO.OfficeLength.Pixels(16),
            Height = OfficeIMO.OfficeLength.Pixels(16),
            Name = "Oversized"
        });
        var codec = new SolidCodec(64, 64);
        var options = new ExcelImageExportOptions {
            Gridlines = null, MaxRasterPixels = 1_500, ImageCodec = codec
        };

        OfficeImageExportResult result = sheet.Range("A1:A1").ToImage(options.WithFormat(OfficeImageExportFormat.Png));

        Assert.Equal(callerDecodedSvg ? 1 : 0, codec.Calls);
        OfficeImageExportDiagnostic diagnostic = Assert.Single(result.Diagnostics,
            d => d.Code == OfficeImageExportDiagnosticCodes.SourceImageDecodeOmitted);
        Assert.Equal("Limited!Oversized", diagnostic.Source);
        Assert.Equal(OfficeConversionLossKind.Omission, diagnostic.LossKind);
        Assert.Equal(OfficeImageExportDiagnosticSeverity.Warning, diagnostic.Severity);
        Assert.True(OfficePngReader.TryDecode(result.Bytes, out OfficeRasterImage? image));
        Assert.Equal(OfficeColor.White, image!.GetPixel(8, 8));

        options.Policy = new OfficeImageExportPolicy { RequireNoOmissions = true };
        OfficeImageExportPolicyException exception = Assert.Throws<OfficeImageExportPolicyException>(() =>
            sheet.Range("A1:A1").ToImage(options.WithFormat(OfficeImageExportFormat.Png)));
        Assert.Contains(exception.Diagnostics, d => d.Code == OfficeImageExportDiagnosticCodes.SourceImageDecodeOmitted &&
            d.Source == "Limited!Oversized" && d.LossKind == OfficeConversionLossKind.Omission);
        Assert.Equal(callerDecodedSvg ? 2 : 0, codec.Calls);
    }

    private static void AddImage(ExcelDocument document, string svg) {
        ExcelSheet sheet = document.AddSheet("Svg");
        sheet.AddImage(1, 1, Encoding.UTF8.GetBytes(svg), new OfficeIMO.Excel.ExcelImageOptions {
            ContentType = "image/svg+xml",
            Width = OfficeIMO.OfficeLength.Pixels(32),
            Height = OfficeIMO.OfficeLength.Pixels(16),
            Name = "Probe"
        });
    }

    private sealed class SolidCodec : IOfficeRasterImageCodec {
        private readonly int _width;
        private readonly int _height;
        internal SolidCodec(int width = 32, int height = 16) { _width = width; _height = height; }
        internal int Calls { get; private set; }
        public bool TryDecode(byte[] encodedBytes, string? contentType, out OfficeRasterImage? image) {
            Calls++;
            image = new OfficeRasterImage(_width, _height, OfficeColor.Red);
            return true;
        }
    }
}
