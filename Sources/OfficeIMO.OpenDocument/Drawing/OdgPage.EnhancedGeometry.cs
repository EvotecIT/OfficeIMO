using OfficeIMO.Drawing;

namespace OfficeIMO.OpenDocument;

public sealed partial class OdgPage {
    private static OdfEnhancedGeometry? ReadEnhancedGeometry(OdgShape shape, double width, double height, OdfConversionReport report, string feature) {
        try {
            OdfEnhancedGeometry geometry = OdfEnhancedGeometry.Read(shape.Element, width, height);
            if (OdfEnhancedGeometry.IsExtruded(shape.Element))
                report.Add(feature + ":extrusion", OdfConversionMappingStatus.Unsupported, message: "The front of an extruded custom shape is drawn without its depth.");
            return geometry;
        } catch (Exception exception) when (exception is FormatException || exception is ArgumentException || exception is NotSupportedException || exception is InvalidDataException || exception is OverflowException) {
            report.Add(feature, OdfConversionMappingStatus.Skipped, message: "Native custom-shape geometry is preserved but not projected: " + exception.Message);
            return null;
        }
    }

    private static void ReportEnhancedText(OdgShape shape, OdfConversionReport report) {
        if (shape.ElementName != "custom-shape") return;
        XElement? geometry = shape.Element.Element(OdfNamespaces.Draw + "enhanced-geometry");
        if (geometry?.Attributes().Any(attribute => attribute.Name == OdfNamespaces.Draw + "text-rotate-angle" && attribute.Value is not ("0" or "0deg") ||
            attribute.Name == OdfNamespaces.Draw + "text-path" && attribute.Value is not ("false" or "0")) == true)
            report.Add("shape:" + shape.Name + ":enhanced-text-area", OdfConversionMappingStatus.Unsupported,
                message: "Text rotated inside a custom shape or set along its path is drawn as ordinary text in the shape.");
    }

    /// <summary>One part of a shape with its own paint. Ordinary shapes have one, custom shapes can have several.</summary>
    private sealed class ShapePart {
        internal ShapePart(OfficeShape geometry, OdfEnhancedPath? source = null) { Geometry = geometry; Source = source; }
        internal OfficeShape Geometry { get; set; }
        internal OdfEnhancedPath? Source { get; }
    }

    private static List<ShapePart> CreateShapeParts(OdfEnhancedGeometry geometry, double width, double height) =>
        geometry.Paths.Select(path => new ShapePart(OfficeShape.Path(Math.Max(width, .001D), Math.Max(height, .001D), path.Commands), path)).ToList();

    /// <summary>Enlarges the canvas of the parts when their outline leaves the frame, and returns how far its corner moved.</summary>
    private static OfficePoint FitShapeCanvas(List<ShapePart> parts) {
        double left = 0D, top = 0D, right = 0D, bottom = 0D;
        foreach (ShapePart part in parts) {
            right = Math.Max(right, part.Geometry.Width); bottom = Math.Max(bottom, part.Geometry.Height);
            if (part.Geometry.Kind != OfficeShapeKind.Path) continue;
            foreach (OfficePathCommand command in part.Geometry.PathCommands) {
                if (command.Kind == OfficePathCommandKind.Close) continue;
                Include(command.Point);
                if (command.Kind is OfficePathCommandKind.CubicBezierTo or OfficePathCommandKind.QuadraticBezierTo) Include(command.ControlPoint1);
                if (command.Kind == OfficePathCommandKind.CubicBezierTo) Include(command.ControlPoint2);
            }
        }
        if (parts.Any(part => part.Geometry.Kind == OfficeShapeKind.Path && (left < 0D || top < 0D || right > part.Geometry.Width || bottom > part.Geometry.Height)))
            foreach (ShapePart part in parts)
                part.Geometry = part.Geometry.CloneWithPath(right - left, bottom - top, part.Geometry.PathCommands.Select(command => command.Translate(left, top)).ToArray());
        return new OfficePoint(left, top);

        void Include(OfficePoint point) {
            left = Math.Min(left, point.X); top = Math.Min(top, point.Y);
            right = Math.Max(right, point.X); bottom = Math.Max(bottom, point.Y);
        }
    }

    private static void PaintShapeParts(OdgShape shape, List<ShapePart> parts, OfficeDrawing local, OdfConversionReport report, OfficeTransform transform) {
        foreach (ShapePart part in parts) {
            OfficeShape geometry = part.Geometry;
            PaintShapePart(shape, part, report, transform);
            if (part.Source == null) {
                if (!ProjectStrokeContours(shape, geometry, local, report)) local.AddShape(geometry, 0, 0);
                continue;
            }
            // Custom shapes fill their open outlines too; only a bare line has ends for markers.
            if (HasFill(geometry) || !ProjectStrokeContours(shape, geometry, local, report)) {
                if (HasFill(geometry) || geometry.StrokeColor.HasValue) local.AddShape(geometry, 0, 0);
            }
        }
    }

    private static void PaintShapePart(OdgShape shape, ShapePart part, OdfConversionReport report, OfficeTransform transform) {
        OfficeShape geometry = part.Geometry;
        ApplyPaint(shape, geometry, report, transform, part.Source != null);
        if (shape.ElementName is "line" or "connector") geometry.FillColor = null;
        if (part.Source == null) return;
        geometry.FillRule = OfficeFillRule.EvenOdd;
        if (!part.Source.Stroked) geometry.StrokeColor = null;
        if (!part.Source.Filled) ClearFill(geometry);
        else if (part.Source.Luminance != 0D && geometry.FillColor is { } color) geometry.FillColor = ChangeLuminance(color, part.Source.Luminance);
    }

    private static OfficeColor ChangeLuminance(OfficeColor color, double amount) {
        byte Channel(byte value) => (byte)Math.Round(amount > 0D ? value + (255 - value) * amount : value * (1D + amount));
        return OfficeColor.FromRgba(Channel(color.R), Channel(color.G), Channel(color.B), color.A);
    }
}
