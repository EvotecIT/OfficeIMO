using System.Globalization;
using System.Text;
using OfficeIMO.Drawing;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint;

internal static partial class PowerPointSlideImageRenderer {
    private static void AddResolvedBackground(PowerPointSlide slide, OfficeDrawing drawing,
        List<OfficeDiagnostic> diagnostics, PowerPointEmbeddedImageReadBudget imageBudget, CancellationToken token) {
        PowerPointSlideBackground background;
        try {
            background = slide.GetBackground(imageBudget.GetBackgroundReadLimit, (bytes, effects) => imageBudget.Recolor(bytes, effects, token));
            if (background.Kind == PowerPointSlideBackgroundKind.Image || background.Tiles != null) {
                imageBudget.Consume(background.ImageByteLength);
            }
        } catch (Exception exception) when (exception is OfficeLimitExceededException or InvalidOperationException or InvalidDataException) {
            AddDiagnostic(
                diagnostics,
                imageBudget.IsExhausted ? OfficeDiagnosticCodes.EmbeddedImageLimit : PowerPointImageExportDiagnosticCodes.InvalidSlideBackgroundImage,
                "Used the configured fallback background because the PowerPoint slide background image exceeded the export limit.",
                OfficeConversionLossKind.Omission);
            return;
        }
        switch (background.Kind) {
            case PowerPointSlideBackgroundKind.None:
                return;
            case PowerPointSlideBackgroundKind.SolidColor:
                if (background.Color is { } color) {
                    AddBackgroundRectangle(drawing, color, fillGradient: null);
                } else {
                    AddDiagnostic(
                        diagnostics,
                        PowerPointImageExportDiagnosticCodes.InvalidSlideBackgroundColor,
                        "Used the configured fallback background because the PowerPoint slide background color could not be parsed.",
                        OfficeConversionLossKind.Omission);
                }
                return;
            case PowerPointSlideBackgroundKind.LinearGradient:
                if (TryCreateGradient(background, out OfficeLinearGradient? gradient)) {
                    AddBackgroundRectangle(drawing, gradient!.Stops[0].Color, gradient);
                } else {
                    AddDiagnostic(
                        diagnostics,
                        PowerPointImageExportDiagnosticCodes.InvalidSlideBackgroundGradient,
                        "Used the configured fallback background because the PowerPoint slide background gradient colors could not be parsed.",
                        OfficeConversionLossKind.Omission);
                }
                return;
            case PowerPointSlideBackgroundKind.Image:
                AddBackgroundImage(drawing, background, diagnostics);
                return;
            case PowerPointSlideBackgroundKind.Unsupported when background.Tiles is { } tiles && tiles.Place(drawing.Width, drawing.Height) is { } corners:
                ReportStoredColors(background, diagnostics);
                foreach (OfficePoint corner in corners) {
                    // Tiles that run over an edge are cut off there. All of them share the bytes of the picture.
                    double left = Math.Max(0D, corner.X), top = Math.Max(0D, corner.Y);
                    double width = Math.Min(drawing.Width, corner.X + tiles.Width) - left, height = Math.Min(drawing.Height, corner.Y + tiles.Height) - top;
                    if (width <= 0D || height <= 0D) continue;
                    drawing.AddClippedImageSharedWithInterpolation(tiles.Image, tiles.ContentType, CreateImageProjection(corner.X, corner.Y, tiles.Width, tiles.Height, 0D, 0D, 0D, 0D,
                        rotationDegrees: 0D, flipHorizontal: false, flipVertical: false), interpolate: true, left, top, OfficeClipPath.Rectangle(width, height), "PowerPoint slide background image");
                }
                return;
            case PowerPointSlideBackgroundKind.Unsupported:
                AddDiagnostic(
                    diagnostics,
                    PowerPointImageExportDiagnosticCodes.UnsupportedSlideBackground,
                    "Used the configured fallback background because " + (background.UnsupportedReason ?? "the PowerPoint slide background is not supported."),
                    OfficeConversionLossKind.Omission);
                return;
        }
    }

    private static void AddBackgroundImage(OfficeDrawing drawing, PowerPointSlideBackground background, List<OfficeDiagnostic> diagnostics) {
        byte[]? bytes = background.ToBytes();
        if (bytes == null || bytes.Length == 0) {
            AddDiagnostic(
                diagnostics,
                PowerPointImageExportDiagnosticCodes.InvalidSlideBackgroundImage,
                "Used the configured fallback background because the PowerPoint slide background image bytes could not be read.",
                OfficeConversionLossKind.Omission);
            return;
        }

        OfficeImageProjection projection = CreateImageProjection(
            0D,
            0D,
            drawing.Width,
            drawing.Height,
            background.ImageCrop.Left,
            background.ImageCrop.Top,
            background.ImageCrop.Right,
            background.ImageCrop.Bottom,
            rotationDegrees: 0D,
            flipHorizontal: false,
            flipVertical: false);
        int before = drawing.Elements.Count;
        TryAddImage(drawing, bytes, background.ImageContentType, projection, "PowerPoint slide background image", diagnostics, null);
        if (drawing.Elements.Count > before) ReportStoredColors(background, diagnostics);
    }

    private static void ReportStoredColors(PowerPointSlideBackground background, List<OfficeDiagnostic> diagnostics) {
        if (background.KeepsStoredColors)
            AddDiagnostic(diagnostics, PowerPointImageExportDiagnosticCodes.UnsupportedSlideBackground,
                "Rendered the picture of a PowerPoint slide background without some of its color changes.", OfficeConversionLossKind.Approximation);
    }

    private static void AddBackgroundRectangle(OfficeDrawing drawing, OfficeColor fillColor, OfficeLinearGradient? fillGradient) {
        OfficeShape shape = OfficeShape.Rectangle(drawing.Width, drawing.Height);
        shape.FillColor = fillColor;
        shape.FillGradient = fillGradient?.Clone();
        shape.StrokeWidth = 0D;
        drawing.AddShape(shape, 0D, 0D);
    }

    private static bool TryCreateGradient(PowerPointSlideBackground background, out OfficeLinearGradient? gradient) {
        gradient = null;
        if (background.GradientStartColor is not { } start || background.GradientEndColor is not { } end) {
            return false;
        }

        gradient = OfficeLinearGradient.FromAngle(start, end, background.GradientAngleDegrees ?? 0D);
        return true;
    }

    private static (double Width, double Height) GetSlideSizePoints(PowerPointSlide slide) {
        long widthEmus = 12192000L;
        long heightEmus = 6858000L;
        OfficeXmlNode size = slide.OwnerDocument is { } document
            ? document.PresentationPartRef.Root.Child(Pml, "sldSz")
            : default;
        // A size that is missing or not positive draws nothing, so the default slide size applies.
        if (size.Int32Attribute("cx") is > 0 and int cx) widthEmus = cx;
        if (size.Int32Attribute("cy") is > 0 and int cy) heightEmus = cy;

        return (PowerPointUnits.ToPoints(widthEmus), PowerPointUnits.ToPoints(heightEmus));
    }
}
