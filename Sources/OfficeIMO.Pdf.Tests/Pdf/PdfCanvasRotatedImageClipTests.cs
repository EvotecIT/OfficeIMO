using System.Text;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfCanvasRotatedImageClipTests {
    private static readonly byte[] Png = PdfPngTestImages.CreateRgbPng(1, 1);

    [Fact]
    public void CanvasClip_KeepsDirectDrawingImagesWhenOnlyTheRotatedFootprintIntersects() {
        var drawing = new OfficeDrawing(60D, 50D)
            .AddImage(
                Png,
                "image/png",
                new OfficeImageProjection(new OfficeImagePlacement(10D, 20D, 40D, 10D), rotationDegrees: 45D));

        byte[] bytes = RenderClippedDrawing(drawing);

        Assert.Contains("/Im1 Do", Encoding.ASCII.GetString(bytes), StringComparison.Ordinal);
    }

    [Fact]
    public void CanvasClip_KeepsImagesWhenOnlyTheRotatedDrawingFootprintIntersects() {
        var drawing = new OfficeDrawing(60D, 50D)
            .AddImage(
                Png,
                "image/png",
                new OfficeImageProjection(new OfficeImagePlacement(10D, 20D, 40D, 10D)));

        byte[] bytes = RenderClippedDrawing(drawing, rotationAngle: 45D);

        Assert.Contains("/Im1 Do", Encoding.ASCII.GetString(bytes), StringComparison.Ordinal);
    }

    [Fact]
    public void CanvasClip_KeepsTheImageOfATileThatRepeatsAwayFromThePageCorner() {
        var tile = new OfficeDrawing(5D, 5D).AddImage(Png, "image/png", new OfficeImageProjection(new OfficeImagePlacement(0D, 0D, 5D, 5D)));
        var drawing = new OfficeDrawing(60D, 50D).AddTilingPattern(tile, new OfficeImagePlacement(0D, 0D, 60D, 50D), 5D, 5D);

        byte[] bytes = RenderClippedDrawing(drawing);

        Assert.Contains("/Resources << /XObject << /Im1 ", Encoding.ASCII.GetString(bytes), StringComparison.Ordinal);
    }

    private static byte[] RenderClippedDrawing(OfficeDrawing drawing, double rotationAngle = 0D) =>
        PdfDocument.Create(new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(120D), global::OfficeIMO.OfficeLength.Points(120D)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(0D), Right = global::OfficeIMO.OfficeLength.Points(0D), Top = global::OfficeIMO.OfficeLength.Points(0D), Bottom = global::OfficeIMO.OfficeLength.Points(0D) }
                },
                CompressContentStreams = false
            })
            .Canvas(canvas => canvas.Clip(global::OfficeIMO.OfficeLength.Points(0D), global::OfficeIMO.OfficeLength.Points(18D), global::OfficeIMO.OfficeLength.Points(120D), global::OfficeIMO.OfficeLength.Points(2D), clipped =>
                clipped.Drawing(drawing, global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(60D), global::OfficeIMO.OfficeLength.Points(50D), rotation: rotationAngle)))
            .ToBytes();
}
