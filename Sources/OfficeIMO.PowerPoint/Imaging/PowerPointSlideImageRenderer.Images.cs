using System.Globalization;
using System.Text;
using OfficeIMO.Drawing;

namespace OfficeIMO.PowerPoint;

internal static partial class PowerPointSlideImageRenderer {
    private static void AddImage(OfficeDrawing drawing, PowerPointImage picture,
        List<OfficeDiagnostic> diagnostics, PowerPointShapeBoundsMapping mapping,
        PowerPointEmbeddedImageReadBudget imageBudget, PowerPointShape? frame = null) {
        // The preview of an embedded object fills the frame of the object.
        frame ??= picture;
        if (!TryGetBounds(frame, drawing, diagnostics, mapping, out double left, out double top, out double width, out double height)) {
            return;
        }

        byte[] bytes;
        try {
            int readLimit = imageBudget.GetNextReadLimit();
            bytes = picture.GetImageBytes(readLimit);
            imageBudget.Consume(bytes.Length);
        } catch (Exception exception) when (exception is OfficeLimitExceededException or InvalidOperationException or InvalidDataException) {
            AddUnsupportedShapeDiagnostic(diagnostics, frame, "Skipped a PowerPoint picture because its embedded image bytes could not be read.");
            return;
        }

        if (bytes.Length == 0) {
            AddUnsupportedShapeDiagnostic(diagnostics, frame, "Skipped a PowerPoint picture because its embedded image bytes are empty.");
            return;
        }

        OfficeImageSourceCrop crop = picture.GetCrop();
        OfficeImageProjection projection = CreateImageProjection(
            left,
            top,
            width,
            height,
            crop.Left,
            crop.Top,
            crop.Right,
            crop.Bottom,
            frame.Rotation ?? 0D,
            frame.HorizontalFlip == true,
            frame.VerticalFlip == true);
        TryAddImage(drawing, bytes, picture.ContentType, projection, DescribeShape(frame), diagnostics, frame);
    }

    private static OfficeImageProjection CreateImageProjection(
        double left,
        double top,
        double width,
        double height,
        double cropLeft,
        double cropTop,
        double cropRight,
        double cropBottom,
        double rotationDegrees,
        bool flipHorizontal,
        bool flipVertical) {
        return new OfficeImageProjection(
            new OfficeImagePlacement(left, top, width, height),
            OfficeImageSourceCrop.FromClampedFractions(cropLeft, cropTop, cropRight, cropBottom),
            rotationDegrees,
            left + (width / 2D),
            top + (height / 2D),
            flipHorizontal,
            flipVertical);
    }

    private static void TryAddImage(
        OfficeDrawing drawing,
        byte[] bytes,
        string? contentType,
        OfficeImageProjection projection,
        string source,
        List<OfficeDiagnostic> diagnostics,
        PowerPointShape? shape) {
        try {
            drawing.AddImage(bytes, contentType, projection, new OfficeDrawingImageOptions { AltText = source });
        } catch (ArgumentOutOfRangeException) {
            if (shape == null) {
                AddDiagnostic(
                    diagnostics,
                    PowerPointImageExportDiagnosticCodes.ImageBoundsUnsupported,
                    "Skipped a PowerPoint image because its projected bounds are outside the slide drawing canvas.",
                    OfficeConversionLossKind.Omission);
            } else {
                AddUnsupportedShapeDiagnostic(diagnostics, shape, "Skipped a PowerPoint image because its projected bounds are outside the slide drawing canvas.");
            }
        }
    }
}
