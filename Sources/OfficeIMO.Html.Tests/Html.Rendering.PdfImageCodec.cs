using OfficeIMO.Drawing;
using OfficeIMO.Html;
using OfficeIMO.Html.Pdf;
using PdfCore = OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class HtmlRenderingTests {
    // Valid 16x16 TIFF with LZMA compression, which needs a caller codec.
    private const string CallerCodecImage = "SUkqAFAAAAD9N3pYWgAAAP8S2UECAQMBACEBFnkgxO7gAv8ADV0Af4A8Fz4mR/wBtzwgAAAAAAAAASGABgAAAADtKJuoAAr8AgAAAAAAWVoKAAABAwABAAAAEAAAAAEBAwABAAAAEAAAAAIBAwADAAAAzgAAAAMBAwABAAAAbYgAAAYBAwABAAAAAgAAABEBBAABAAAACAAAABUBAwABAAAAAwAAABYBAwABAAAAEAAAABcBBAABAAAASAAAABwBAwABAAAAAQAAAAAAAAAIAAgACAA=";

    [Theory]
    [InlineData("")]
    [InlineData("opacity:.5")]
    [InlineData("clip-path:inset(0)")]
    public void HtmlPdf_ConfiguredRasterCodecPreservesNestedImages(string style) {
        var codec = new PdfRasterCodec(OfficeColor.Red);
        var document = HtmlConversionDocument.Parse("<img style='" + style + "' src='data:image/tiff;base64," + CallerCodecImage + "'>");
        var result = document.RenderPdf(HtmlRenderRequest.Create(HtmlRenderIntentProfile.PrintPaged,
            HtmlRenderEncoder.Pdf, new HtmlPdfExportOptions { ImageCodec = codec }));
        Assert.True(codec.Calls > 0);
        Assert.DoesNotContain(result.Output.Warnings, x => x.Code == HtmlPdfDiagnosticCodes.ImagePayloadOmitted);
        Assert.Equal(OfficeColor.Red, ExtractImagePixel(result.Value.ToBytes()));
    }

    [Fact]
    public void HtmlPdf_ImagePreparationDoesNotReuseAnotherExportsCodecDecision() {
        var document = HtmlConversionDocument.Parse("<img src='data:image/tiff;base64," + CallerCodecImage + "'>");
        byte[] Render(IOfficeRasterImageCodec? codec) => document.RenderPdf(HtmlRenderRequest.Create(
            HtmlRenderIntentProfile.PrintPaged, HtmlRenderEncoder.Pdf, new HtmlPdfExportOptions { ImageCodec = codec })).Value.ToBytes();
        Assert.Empty(PdfCore.PdfImageExtractor.ExtractImages(Render(null)));
        Assert.Equal(OfficeColor.Red, ExtractImagePixel(Render(new PdfRasterCodec(OfficeColor.Red))));
        Assert.Equal(OfficeColor.Blue, ExtractImagePixel(Render(new PdfRasterCodec(OfficeColor.Blue))));
    }

    [Fact]
    public void HtmlPdf_ImageCodecCannotBypassRasterPixelLimit() {
        var codec = new PdfRasterCodec(OfficeColor.Red);
        var document = HtmlConversionDocument.Parse("<img src='data:image/tiff;base64," + CallerCodecImage + "'>");
        var result = document.RenderPdf(HtmlRenderRequest.Create(HtmlRenderIntentProfile.PrintPaged,
            HtmlRenderEncoder.Pdf, new HtmlPdfExportOptions { ImageCodec = codec, MaxRasterPixels = 255 }));
        Assert.Equal(0, codec.Calls);
        Assert.Empty(PdfCore.PdfImageExtractor.ExtractImages(result.Value.ToBytes()));
        Assert.Contains(result.Output.Warnings, x => x.Code == HtmlPdfDiagnosticCodes.ImagePayloadOmitted);
    }

    [Fact]
    public void HtmlPdf_StaticImageSelectionReportsDiscardedAnimation() {
        // Independently generated one-frame GIF with a nonzero playback duration.
        var document = HtmlConversionDocument.Parse("<img src='data:image/gif;base64,R0lGODlhAQABAIEAAP8AAAAAAAAAAAAAACH/C05FVFNDQVBFMi4wAwEAAAAh+QQACgAAACwAAAAAAQABAAAIBAABBAQAOw=='>");
        var result = document.RenderPdf(HtmlRenderRequest.Create(HtmlRenderIntentProfile.PrintPaged, HtmlRenderEncoder.Pdf));
        Assert.Single(PdfCore.PdfImageExtractor.ExtractImages(result.Value.ToBytes()));
        Assert.Contains(result.Output.Warnings, x => x.Code == HtmlPdfDiagnosticCodes.ImageStaticFrameSelected
            && x.LossKind == OfficeConversionLossKind.Omission);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void HtmlPdf_StaticApngSelectionReportsLossAcrossDrawingEffects(bool drawingEffect) {
        const string apng = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAACGFjVEwAAAACAAAAAPONk3AAAAAaZmNUTAAAAAAAAAABAAAAAQAAAAAAAAAAAGQD6AAAs35jzQAAAA1JREFUeJxj+M/A8B8ABQAB/4mZPR0AAAAaZmNUTAAAAAEAAAABAAAAAQAAAAAAAAAAAGQD6AAAKA2JGQAAABFmZEFUAAAAAnicY2Bg+P8fAAMCAf/1e6XXAAAAAElFTkSuQmCC";
        var document = HtmlConversionDocument.Parse(ImageHtml("image/png", apng, drawingEffect));
        var result = document.RenderPdf(HtmlRenderRequest.Create(HtmlRenderIntentProfile.PrintPaged, HtmlRenderEncoder.Pdf));
        Assert.Contains(result.Output.Warnings, x => x.Code == HtmlPdfDiagnosticCodes.ImageStaticFrameSelected
            && x.LossKind == OfficeConversionLossKind.Omission);
        Assert.NotEmpty(PdfCore.PdfImageExtractor.ExtractImages(result.Value.ToBytes()));
        if (drawingEffect) Assert.Contains(result.Output.Warnings, x => x.Code == "HtmlPdfDrawingEffectRasterized");
    }

    [Theory]
    [InlineData(16, false, true)]
    [InlineData(1, false, false)]
    [InlineData(16, true, false)]
    public void HtmlPdf_RasterizedDrawingEffectUsesInspectedCodecBoundary(int size, bool malformed, bool visible) {
        byte[] bytes = Convert.FromBase64String(CallerCodecImage);
        if (malformed) { bytes[4] = 0; bytes[5] = 0; }
        var codec = new PdfRasterCodec(OfficeColor.Red, size);
        var document = HtmlConversionDocument.Parse(ImageHtml("image/tiff", Convert.ToBase64String(bytes), true));
        var result = document.RenderPdf(HtmlRenderRequest.Create(HtmlRenderIntentProfile.PrintPaged,
            HtmlRenderEncoder.Pdf, new HtmlPdfExportOptions { ImageCodec = codec }));
        Assert.Equal(malformed ? 0 : 1, codec.Calls);
        Assert.Contains(result.Output.Warnings, x => x.Code == "HtmlPdfDrawingEffectRasterized");
        // Malformed metadata is rejected during SVG import; an invalid caller
        // result is rejected later during raster preparation. Both report loss.
        if (!visible) Assert.Contains(result.Output.Warnings, x => x.Code ==
            (malformed ? HtmlRenderDiagnosticCodes.SvgContentUnsupported : HtmlPdfDiagnosticCodes.ImagePayloadOmitted)
            && x.LossKind == OfficeConversionLossKind.Omission);
        var embedded = Assert.Single(PdfCore.PdfImageExtractor.ExtractImages(result.Value.ToBytes()));
        Assert.True(OfficePngReader.TryDecode(embedded.Bytes, out var image));
        Assert.Equal(visible ? OfficeColor.Red : OfficeColor.Transparent, image!.GetPixel(8, 8));
    }

    private static string ImageHtml(string contentType, string base64, bool drawingEffect) {
        string src = "data:" + contentType + ";base64," + base64;
        if (!drawingEffect) return "<img src='" + src + "'>";
        // PDF weighs the colours of a luminance mask differently than SVG, so a mask with colours is rasterized.
        string svg = "<svg xmlns='http://www.w3.org/2000/svg' width='16' height='16'>"
            + "<mask id='m' maskUnits='userSpaceOnUse' x='0' y='0' width='16' height='16'><rect width='1' height='1' fill='yellow'/><rect width='16' height='16' fill='white'/></mask>"
            + "<g mask='url(#m)'><image href='" + src + "' width='16' height='16'/></g></svg>";
        return "<img width='16' height='16' src='data:image/svg+xml;base64,"
            + Convert.ToBase64String(System.Text.Encoding.UTF8.GetBytes(svg)) + "'>";
    }

    private static OfficeColor ExtractImagePixel(byte[] pdf) {
        var embedded = Assert.Single(PdfCore.PdfImageExtractor.ExtractImages(pdf));
        Assert.True(OfficePngReader.TryDecode(embedded.Bytes, out var image));
        return image!.GetPixel(8, 8);
    }

    private sealed class PdfRasterCodec : IOfficeRasterImageCodec {
        private readonly OfficeColor _color;
        internal int Calls;
        private readonly int _size;
        internal PdfRasterCodec(OfficeColor color, int size = 16) { _color = color; _size = size; }
        public bool TryDecode(byte[] bytes, string? contentType, out OfficeRasterImage? image) {
            image = null;
            // This fixture codec supports TIFF, not the containing SVG.
            if (bytes.Length < 4 || bytes[0] != (byte)'I' || bytes[2] != 42) return false;
            Calls++;
            image = new OfficeRasterImage(_size, _size, _color);
            return true;
        }
    }
}
