using OfficeIMO.Drawing;
using OfficeIMO.Ocr;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>An engine that reads a page only when its red mark is at the top left, and that finds the way to turn it.</summary>
internal sealed class OcrScanFixture {
    private static readonly OfficeColor Mark = OfficeColor.FromRgb(200, 0, 0);

    internal OcrScanFixture() => Engine = new DelegateOcrEngine("fixture", (request, _) => {
        Requests.Add(request);
        OfficeRasterImage image = OfficeRasterImage.Load(request.Payload);
        (double x, double y) = ReadsEverything ? (0D, 0D) : FindMark(image);
        bool left = x < image.Width / 2D, top = y < image.Height / 2D;
        if (request.Operation == OcrOperation.DetectOrientation) {
            return Task.FromResult(new OcrResult { Orientation = new OcrOrientationResult {
                ClockwiseRotationDegrees = left ? top ? 0 : 90 : top ? 270 : 180, Confidence = 0.8D
            } });
        }
        if (!ReadsEverything) Assert.Equal((image.Width, image.Height), (request.PixelWidth, request.PixelHeight));
        bool upright = left && top;
        return Task.FromResult(new OcrResult { Text = upright ? "Readable" : "Garbled", Spans = new[] { new OcrTextSpan {
            Text = upright ? "Readable" : "Garbled", Level = OcrTextSpanLevel.Word, Confidence = upright ? 0.95D : 0.3D,
            Region = new OcrRegion { X = Math.Max(0D, x - 10D), Y = Math.Max(0D, y - 5D), Width = 20, Height = 10 }
        } } });
    }, new OcrEngineCapabilities { SupportsOrientationDetection = true });

    internal bool ReadsEverything { get; set; }
    internal DelegateOcrEngine Engine { get; }
    internal List<OcrRequest> Requests { get; } = new();

    internal static (double X, double Y) FindMark(OfficeRasterImage image) {
        double sumX = 0D, sumY = 0D;
        int count = 0;
        for (int y = 0; y < image.Height; y++) {
            for (int x = 0; x < image.Width; x++) {
                OfficeColor color = image.GetPixel(x, y);
                if (color.R < 150 || color.G > 60) continue;
                sumX += x + 0.5D;
                sumY += y + 0.5D;
                count++;
            }
        }
        return (sumX / count, sumY / count);
    }

    internal static OfficeRasterImage CreatePage() {
        var page = new OfficeRasterImage(500, 700, OfficeColor.White);
        var random = new Random(3);
        for (int y = 100; y < 620; y += 26) {
            int end = random.Next(300, 430);
            for (int x = 70; x < end; x += random.Next(9, 16)) {
                int height = random.Next(3) == 0 ? 12 : 8;
                page.FillRectangle(x, y - height, 6, height, OfficeColor.Black);
            }
        }
        page.FillRectangle(70, 40, 40, 20, Mark);
        return page;
    }

    internal static OfficeRasterImage Rotate(OfficeRasterImage page, double degrees) {
        OfficeTransform rotation = OfficeTransform.RotateDegrees(degrees);
        var bounds = rotation.TransformRectangleBounds(0D, 0D, page.Width, page.Height);
        return OfficeRasterResampler.Transform(page, rotation.Then(OfficeTransform.Translate(-bounds.Left, -bounds.Top)),
            (int)Math.Ceiling(bounds.Right - bounds.Left - 1E-7), (int)Math.Ceiling(bounds.Bottom - bounds.Top - 1E-7), OfficeColor.White);
    }
}
