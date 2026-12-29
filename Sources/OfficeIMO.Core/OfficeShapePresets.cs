namespace OfficeIMO.Drawing;

/// <summary>
/// Creates reusable <see cref="OfficeShape"/> descriptors for DrawingML preset geometries. The outlines are drawn from
/// measured proportions of the shapes Office draws, in their own size and with the adjustments a document stores.
/// </summary>
internal static partial class OfficeShapePresets {
    private static readonly IReadOnlyDictionary<string, long> NoAdjustments = new Dictionary<string, long>();

    /// <summary>Attempts to create a shape for a DrawingML preset name such as <c>rect</c> or <c>rightArrow</c>, at its default adjustments.</summary>
    public static bool TryCreate(string? presetName, double width, double height, out OfficeShape? shape) =>
        TryCreate(presetName, width, height, null, out shape);

    /// <summary>Attempts to create a shape for a DrawingML preset name, mirrored as requested.</summary>
    public static bool TryCreate(string? presetName, double width, double height, bool horizontalFlip, bool verticalFlip, out OfficeShape? shape) =>
        TryCreate(presetName, width, height, null, out shape, horizontalFlip: horizontalFlip, verticalFlip: verticalFlip);

    /// <summary>
    /// Creates a preset shape as one outline, using the adjustments a document stores for it. An adjustment that is not stored
    /// has the default of the format. They are resolved in the shape's own size, before <paramref name="scaleX"/> and
    /// <paramref name="scaleY"/> stretch it into <paramref name="width"/> by <paramref name="height"/>, as a group does.
    /// </summary>
    internal static bool TryCreate(string? presetName, double width, double height, IReadOnlyDictionary<string, long>? adjustments, out OfficeShape? shape,
        double scaleX = 1D, double scaleY = 1D, bool horizontalFlip = false, bool verticalFlip = false) {
        shape = TryCreateGeometry(presetName, width, height, adjustments, out OfficePresetGeometry? geometry, scaleX, scaleY, horizontalFlip, verticalFlip)
            ? geometry!.Outline : null;
        return shape != null;
    }

    /// <summary>Creates a preset shape with its separately toned or stroked parts and the area of its text.</summary>
    internal static bool TryCreateGeometry(string? presetName, double width, double height, IReadOnlyDictionary<string, long>? adjustments,
        out OfficePresetGeometry? geometry, double scaleX = 1D, double scaleY = 1D, bool horizontalFlip = false, bool verticalFlip = false) {
        geometry = null;
        string name = NormalizePresetName(presetName);
        if (name.Length == 0 || !IsFiniteNonNegative(width) || !IsFiniteNonNegative(height) || !(scaleX > 0D) || !(scaleY > 0D)
            || double.IsInfinity(scaleX) || double.IsInfinity(scaleY)) return false;
        if (name is "line" or "straightconnector1" or "lineinv") {
            if (width == 0D && height == 0D) return false;
            bool up = verticalFlip != (name == "lineinv");
            geometry = new OfficePresetGeometry(OfficeShape.Line(horizontalFlip ? width : 0D, up ? height : 0D, horizontalFlip ? 0D : width, up ? 0D : height));
            return true;
        }
        if (!HasArea(width, height)) return false;
        var pen = new OfficePresetPen(width, height, scaleX, scaleY, horizontalFlip, verticalFlip, adjustments ?? NoAdjustments);
        if (!Draw(name, pen)) return false;
        geometry = pen.Finish();
        return true;
    }

    /// <summary>
    /// All adjustments of a preset with the values of a shape that has none, in the order of the format. Excel can't open a file with a
    /// preset that has only some of them.
    /// </summary>
    internal static IReadOnlyDictionary<string, long> GetDefaultAdjustments(string? presetName) {
        var defaults = new SortedDictionary<string, long>(StringComparer.Ordinal);
        string name = NormalizePresetName(presetName);
        // Some flowchart symbols are drawn as other presets, but can't be adjusted.
        if (!name.StartsWith("flowchart", StringComparison.Ordinal)) Draw(name, new OfficePresetPen(100D, 100D, 1D, 1D, false, false, NoAdjustments, defaults));
        return defaults;
    }

    private static bool Draw(string name, OfficePresetPen pen) => DrawBasic(name, pen) || DrawArrow(name, pen) || DrawFlowchart(name, pen) || DrawConnector(name, pen)
        || DrawCallout(name, pen) || DrawCurved(name, pen) || DrawActionButton(name, pen);

    internal static OfficePathCommand[] CreateRoundedRectanglePath(double width, double height, double radius) {
        if (radius == 0D) return new[] { OfficePathCommand.MoveTo(0, 0), OfficePathCommand.LineTo(width, 0),
            OfficePathCommand.LineTo(width, height), OfficePathCommand.LineTo(0, height), OfficePathCommand.Close() };
        const double k = 0.5522847498307936D;
        double c = radius * k, right = width - radius, bottom = height - radius;
        return new[] { OfficePathCommand.MoveTo(radius, 0), OfficePathCommand.LineTo(right, 0),
            OfficePathCommand.CubicBezierTo(right + c, 0, width, radius - c, width, radius), OfficePathCommand.LineTo(width, bottom),
            OfficePathCommand.CubicBezierTo(width, bottom + c, right + c, height, right, height), OfficePathCommand.LineTo(radius, height),
            OfficePathCommand.CubicBezierTo(radius - c, height, 0, bottom + c, 0, bottom), OfficePathCommand.LineTo(0, radius),
            OfficePathCommand.CubicBezierTo(0, radius - c, radius - c, 0, radius, 0), OfficePathCommand.Close() };
    }

    internal static List<OfficePathCommand> CreateEllipsePath(double centerX, double centerY, double radiusX, double radiusY, bool clockwise) {
        const double k = 0.5522847498307936D;
        if (clockwise) {
            return new List<OfficePathCommand> {
                OfficePathCommand.MoveTo(centerX + radiusX, centerY),
                OfficePathCommand.CubicBezierTo(centerX + radiusX, centerY + radiusY * k, centerX + radiusX * k, centerY + radiusY, centerX, centerY + radiusY),
                OfficePathCommand.CubicBezierTo(centerX - radiusX * k, centerY + radiusY, centerX - radiusX, centerY + radiusY * k, centerX - radiusX, centerY),
                OfficePathCommand.CubicBezierTo(centerX - radiusX, centerY - radiusY * k, centerX - radiusX * k, centerY - radiusY, centerX, centerY - radiusY),
                OfficePathCommand.CubicBezierTo(centerX + radiusX * k, centerY - radiusY, centerX + radiusX, centerY - radiusY * k, centerX + radiusX, centerY),
                OfficePathCommand.Close()
            };
        }

        return new List<OfficePathCommand> {
            OfficePathCommand.MoveTo(centerX + radiusX, centerY),
            OfficePathCommand.CubicBezierTo(centerX + radiusX, centerY - radiusY * k, centerX + radiusX * k, centerY - radiusY, centerX, centerY - radiusY),
            OfficePathCommand.CubicBezierTo(centerX - radiusX * k, centerY - radiusY, centerX - radiusX, centerY - radiusY * k, centerX - radiusX, centerY),
            OfficePathCommand.CubicBezierTo(centerX - radiusX, centerY + radiusY * k, centerX - radiusX * k, centerY + radiusY, centerX, centerY + radiusY),
            OfficePathCommand.CubicBezierTo(centerX + radiusX * k, centerY + radiusY, centerX + radiusX, centerY + radiusY * k, centerX + radiusX, centerY),
            OfficePathCommand.Close()
        };
    }

    private static string NormalizePresetName(string? presetName) {
        if (string.IsNullOrWhiteSpace(presetName)) {
            return string.Empty;
        }

        var chars = new char[presetName!.Length];
        int count = 0;
        for (int i = 0; i < presetName.Length; i++) {
            char value = presetName[i];
            if (char.IsLetterOrDigit(value)) {
                chars[count++] = char.ToLowerInvariant(value);
            }
        }

        if (count == 0) {
            return string.Empty;
        }

        string normalized = new string(chars, 0, count);
        const string openXmlEnumPrefix = "shapetypevaluesinnertext";
        if (normalized.StartsWith(openXmlEnumPrefix, StringComparison.Ordinal)) {
            return normalized.Substring(openXmlEnumPrefix.Length);
        }

        return normalized;
    }

    private static bool HasArea(double width, double height) => width > 0D && height > 0D;

    private static bool IsFiniteNonNegative(double value) => !double.IsNaN(value) && !double.IsInfinity(value) && value >= 0D;
}
