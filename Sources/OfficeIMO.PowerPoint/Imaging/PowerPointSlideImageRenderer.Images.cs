using System.Globalization;
using System.Text;
using OfficeIMO.Drawing;

namespace OfficeIMO.PowerPoint;

internal static partial class PowerPointSlideImageRenderer {
    private static void AddImage(OfficeDrawing drawing, PowerPointImage picture,
        List<OfficeDiagnostic> diagnostics, PowerPointShapeBoundsMapping mapping,
        PowerPointEmbeddedImageReadBudget imageBudget, PowerPointShape? frame = null, CancellationToken token = default) {
        // The preview of an embedded object fills the frame of the object.
        frame ??= picture;
        if (!TryGetBounds(frame, drawing, diagnostics, mapping, out double left, out double top, out double width, out double height)) {
            return;
        }

        byte[] bytes;
        try {
            bytes = picture.GetImageBytes(imageBudget.Read);
        } catch (Exception exception) when (exception is OfficeLimitExceededException or InvalidOperationException or InvalidDataException) {
            AddUnsupportedShapeDiagnostic(diagnostics, frame, "Skipped a PowerPoint picture because its embedded image bytes could not be read." +
                (exception is OfficeLimitExceededException ? " " + exception.Message : string.Empty));
            return;
        }

        if (bytes.Length == 0) {
            AddUnsupportedShapeDiagnostic(diagnostics, frame, "Skipped a PowerPoint picture because its embedded image bytes are empty.");
            return;
        }

        OfficeImageSourceCrop crop = picture.GetCrop();
        string? contentType = picture.ContentType;
        byte[] recolored = RecolorPicture(picture, bytes, CreatePaintContext(left, top, diagnostics, mapping, imageBudget, token), () => ReadRasterFallback(picture, imageBudget));
        if (!ReferenceEquals(recolored, bytes) && OfficeImageReader.TryIdentifyByContent(bytes = recolored, null, out OfficeImageInfo drawn)) contentType = drawn.ContentType;
        if (HasPictureAppearance(picture)) {
            // The shape carries the turn and the crop is part of what fills it.
            PowerPointShapePaintContext context = CreatePaintContext(left, top, diagnostics, mapping, imageBudget, token);
            OfficeDrawing? content = CreatePictureDrawing(picture, bytes, contentType, new OfficeImagePlacement(0D, 0D, width, height), width, height, context, DescribeShape(frame), out string? reason, frame);
            if (content != null) drawing.AddDrawingForClippedRendering(content, left, top, null);
            else AddUnsupportedShapeDiagnostic(diagnostics, frame, "Skipped a PowerPoint picture because " + reason + ".");
            return;
        }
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
        TryAddImage(drawing, bytes, contentType, projection, DescribeShape(frame), diagnostics, frame);
    }

    private static OfficeXmlNode PictureBlip(PowerPointImage picture) => picture.XmlElement.Child(Pml, "blipFill").Child(D, "blip");

    /// <summary>Whether a picture shows more than its image in a rectangle: another outline, a fill, a line, an effect or transparency.</summary>
    internal static bool HasPictureAppearance(PowerPointImage picture) {
        if (!picture.XmlElement.Is(Pml, "pic")) return false;
        OfficeXmlNode geometry = picture.GeometryPropertiesForExport();
        OfficeXmlNode effects = picture.EffectsForExport(out _);
        return !geometry.Child(D, "custGeom").IsNone || geometry.Child(D, "prstGeom").Attribute("prst") is not (null or "rect")
            || !effects.IsNone && !effects.FirstChild.IsNone || HasVisibleFrame(picture) || ResolvePictureOpacity(PictureBlip(picture)) < 1D;
    }

    /// <summary>Draws a picture, already recolored, inside its outline, with its line and effects.</summary>
    internal static OfficeDrawing? CreatePictureDrawing(PowerPointImage picture, byte[] bytes, string? contentType, OfficeImagePlacement placement,
        double width, double height, PowerPointShapePaintContext context, string? altText, out string? reason, PowerPointShape? frame = null,
        PowerPointDrawnPart drawn = PowerPointDrawnPart.All) {
        var image = new OfficeDrawing(placement.Width, placement.Height);
        image.AddImage(bytes, contentType, new OfficeImageProjection(new OfficeImagePlacement(0D, 0D, placement.Width, placement.Height), picture.GetCrop()),
            new OfficeDrawingImageOptions { AltText = altText, Opacity = ResolvePictureOpacity(PictureBlip(picture)) });
        var content = new OfficeDrawing(width, height).AddDrawingForClippedRendering(image, placement.X, placement.Y, null);
        return CreateShapeDrawing(picture, width, height, context, out reason, picture: content, placed: frame, drawn: drawn);
    }

    /// <summary>Reads the raster copy of an SVG picture, or returns null when there is none or the limits do not allow it.</summary>
    internal static byte[]? ReadRasterFallback(PowerPointImage picture, PowerPointEmbeddedImageReadBudget imageBudget) {
        try {
            return picture.TryGetRasterFallback(imageBudget.Read, out byte[] fallback) ? fallback : null;
        } catch (Exception exception) when (exception is OfficeLimitExceededException or InvalidOperationException or InvalidDataException) {
            return null;
        }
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
