using OfficeIMO.Drawing;

namespace OfficeIMO.OpenDocument;

public abstract partial class OdfShape {
    private const string SharedDefinitionPrefix = "OfficeIMO_";

    /// <summary>
    /// Stroke dash preset. <see cref="OfficeStrokeDashStyle.Solid"/> selects a solid stroke; other presets reference a shared
    /// native dash definition sized relative to the stroke width, created on first use. The getter returns null when the shape
    /// has no stroke or its native dash pattern matches no preset; <see cref="StrokeDashName"/> keeps the native definition.
    /// </summary>
    public OfficeStrokeDashStyle? StrokeDashStyle {
        get {
            string? mode = ReadGraphicProperty(OdfNamespaces.Draw + "stroke");
            if (mode == null || mode == "none") return null;
            if (mode != "dash") return OfficeStrokeDashStyle.Solid;
            OdfStrokeDashPattern? pattern = ResolveStrokeDash();
            if (pattern == null) return null;
            foreach (OfficeStrokeDashStyle preset in DashPresets) {
                if (DashPresetMatches(DashPattern(preset), pattern)) return preset;
            }
            return null;
        }
        set {
            if (value.HasValue && !Enum.IsDefined(typeof(OfficeStrokeDashStyle), value.Value)) throw new ArgumentOutOfRangeException(nameof(value));
            if (value is null or OfficeStrokeDashStyle.Solid) { StrokeDashName = null; return; }
            OdfStrokeDashPattern pattern = DashPattern(value.Value);
            string name = SharedDefinitionPrefix + "Dash_" + value.Value;
            OdfStrokeDash? existing = Document.Styles.FindStrokeDash(name);
            if (existing == null) Document.Styles.CreateStrokeDash(name, pattern);
            else if (!DashPresetMatches(pattern, existing.Pattern)) throw new InvalidOperationException("The stroke-dash definition '" + name + "' no longer matches its preset.");
            StrokeDashName = name;
        }
    }

    /// <summary>
    /// Line start marker with width and length in points, or null when the start has no marker. Setting a marker references a
    /// shared native marker definition created on first use; <see cref="OfficeLineMarkerKind.None"/> or null removes the marker.
    /// Native markers that were not authored through this property return null; <see cref="StrokeStartMarkerName"/> keeps them.
    /// </summary>
    public OfficeLineMarker? StrokeStartMarker { get => ReadSharedMarker("start"); set => WriteSharedMarker("start", value); }

    /// <summary>
    /// Line end marker with width and length in points, or null when the end has no marker. Setting a marker references a
    /// shared native marker definition created on first use; <see cref="OfficeLineMarkerKind.None"/> or null removes the marker.
    /// Native markers that were not authored through this property return null; <see cref="StrokeEndMarkerName"/> keeps them.
    /// </summary>
    public OfficeLineMarker? StrokeEndMarker { get => ReadSharedMarker("end"); set => WriteSharedMarker("end", value); }

    /// <summary>
    /// Shape fill in the shared model. Solid fills, no fill, two-stop linear gradients, three-stop symmetric (axial) linear gradients and
    /// two-stop circle or rectangle path gradients map to native fills; gradients reference a shared native definition. The getter
    /// returns null when the fill is unset or uses a native form outside that set (bitmap, hatch, borders or intensities), which
    /// <see cref="FillGradientName"/> and the native style keep. Pattern and picture fills throw <see cref="NotSupportedException"/>.
    /// </summary>
    public OfficeShapeFill? Fill {
        get {
            switch (ReadGraphicProperty(OdfNamespaces.Draw + "fill")) {
                case "none": return OfficeShapeFill.None;
                case "solid": return FillColor is OfficeColor color ? OfficeShapeFill.Solid(color) : null;
                case "gradient":
                    string? name = FillGradientName;
                    OdfGradientPattern? pattern = name == null ? null : Document.Styles.FindGradient(name)?.Pattern;
                    return pattern == null ? null : ToSharedFill(pattern);
                default: return null;
            }
        }
        set {
            ArgumentNullException.ThrowIfNull(value);
            switch (value.Kind) {
                case OfficeShapeFillKind.None: FillColor = null; break;
                case OfficeShapeFillKind.Solid: FillColor = value.Color; break;
                case OfficeShapeFillKind.LinearGradient:
                case OfficeShapeFillKind.PathGradient:
                    FillGradientName = CreateSharedGradient(ToNativeGradient(value)); break;
                default: throw new NotSupportedException("OpenDocument shapes do not support " + value.Kind + " fills through the shared model.");
            }
        }
    }

    private static readonly OfficeStrokeDashStyle[] DashPresets = {
        OfficeStrokeDashStyle.Dash, OfficeStrokeDashStyle.Dot, OfficeStrokeDashStyle.DashDot, OfficeStrokeDashStyle.DashDotDot,
        OfficeStrokeDashStyle.LongDash, OfficeStrokeDashStyle.LongDashDot, OfficeStrokeDashStyle.LongDashDotDot,
        OfficeStrokeDashStyle.SystemDash, OfficeStrokeDashStyle.SystemDot, OfficeStrokeDashStyle.SystemDashDot, OfficeStrokeDashStyle.SystemDashDotDot
    };

    // Dash and gap lengths follow the DrawingML presets, as percentages of the stroke width.
    private static OdfStrokeDashPattern DashPattern(OfficeStrokeDashStyle preset) => preset switch {
        OfficeStrokeDashStyle.Dash => Dashes(400, 300),
        OfficeStrokeDashStyle.Dot => Dashes(100, 300),
        OfficeStrokeDashStyle.DashDot => Dashes(400, 300, 1),
        OfficeStrokeDashStyle.DashDotDot => Dashes(400, 300, 2),
        OfficeStrokeDashStyle.LongDash => Dashes(800, 300),
        OfficeStrokeDashStyle.LongDashDot => Dashes(800, 300, 1),
        OfficeStrokeDashStyle.LongDashDotDot => Dashes(800, 300, 2),
        OfficeStrokeDashStyle.SystemDash => Dashes(300, 100),
        OfficeStrokeDashStyle.SystemDot => Dashes(100, 100),
        OfficeStrokeDashStyle.SystemDashDot => Dashes(300, 100, 1),
        OfficeStrokeDashStyle.SystemDashDotDot => Dashes(300, 100, 2),
        _ => throw new ArgumentOutOfRangeException(nameof(preset))
    };

    private static OdfStrokeDashPattern Dashes(double dash, double gap, int dots = 0) => new(1, OdfDashLength.OfStrokeWidth(dash),
        OdfDashLength.OfStrokeWidth(gap), dots, dots > 0 ? OdfDashLength.OfStrokeWidth(100) : null);

    private static bool DashPresetMatches(OdfStrokeDashPattern preset, OdfStrokeDashPattern actual) =>
        preset.DashCount == actual.DashCount && preset.DashLength.Equals(actual.DashLength) && preset.Distance.Equals(actual.Distance) &&
        preset.SecondDashCount == actual.SecondDashCount && Nullable.Equals(preset.SecondDashLength, actual.SecondDashLength) &&
        preset.RoundCaps == actual.RoundCaps;

    private OfficeLineMarker? ReadSharedMarker(string end) {
        string? name = ReadMarkerName(end);
        if (name == null) return null;
        if (!name.StartsWith(SharedDefinitionPrefix + "Marker_", StringComparison.Ordinal)) return null;
        string kindText = name.Substring((SharedDefinitionPrefix + "Marker_").Length);
        int separator = kindText.IndexOf('_');
        if (separator > 0) kindText = kindText.Substring(0, separator);
        if (!Enum.TryParse(kindText, out OfficeLineMarkerKind kind) || kind == OfficeLineMarkerKind.None) return null;
        OdfMarker? marker = Document.Styles.FindMarker(name);
        OfficeLength? width = ReadMarkerWidth(end);
        if (marker == null || width == null) return null;
        string[] box = marker.Geometry.ViewBox.Split(new[] { ' ', ',' }, StringSplitOptions.RemoveEmptyEntries);
        if (box.Length != 4 || !double.TryParse(box[2], NumberStyles.Float, CultureInfo.InvariantCulture, out double boxWidth) ||
            !double.TryParse(box[3], NumberStyles.Float, CultureInfo.InvariantCulture, out double boxHeight) || boxWidth <= 0) return null;
        double points = width.Value.ToPoints();
        return new OfficeLineMarker(kind, points, points * boxHeight / boxWidth);
    }

    private void WriteSharedMarker(string end, OfficeLineMarker? marker) {
        if (marker == null || marker.Kind == OfficeLineMarkerKind.None) {
            WriteMarkerName(end, null);
            WriteMarkerWidth(end, null);
            WriteMarkerCenter(end, null);
            return;
        }
        if (!Enum.IsDefined(typeof(OfficeLineMarkerKind), marker.Kind))
            throw new ArgumentOutOfRangeException(nameof(marker), marker.Kind, "Unsupported line marker shape.");
        if (!(marker.Width > 0) || !(marker.Length > 0) || double.IsInfinity(marker.Width) || double.IsInfinity(marker.Length))
            throw new ArgumentOutOfRangeException(nameof(marker), "Marker width and length must be positive and finite.");
        // The view box keeps the marker's length-to-width ratio; native markers scale to the declared width.
        int ratio = (int)Math.Round(marker.Length / marker.Width * 1000);
        if (ratio < 1) ratio = 1;
        string name = SharedDefinitionPrefix + "Marker_" + marker.Kind + "_" + ratio.ToString(CultureInfo.InvariantCulture);
        if (Document.Styles.FindMarker(name) == null)
            Document.Styles.CreateMarker(name, new OdfMarkerGeometry("0 0 1000 " + ratio.ToString(CultureInfo.InvariantCulture), MarkerPath(marker.Kind, 1000, ratio)));
        WriteMarkerName(end, name);
        WriteMarkerWidth(end, OdfLength.Points(marker.Width));
        WriteMarkerCenter(end, marker.Kind is OfficeLineMarkerKind.Oval or OfficeLineMarkerKind.Diamond ? true : null);
    }

    // Native markers point up: the tip sits at the top edge of the view box.
    private static string MarkerPath(OfficeLineMarkerKind kind, double w, double h) {
        string F(double value) => OfficeIMO.Core.Internal.OfficeRoundTripText.Format(Math.Round(value, 3), CultureInfo.InvariantCulture);
        double cx = w / 2, cy = h / 2, k = 0.5522847498;
        return kind switch {
            OfficeLineMarkerKind.Triangle => $"M{F(cx)} 0L{F(w)} {F(h)}L0 {F(h)}Z",
            OfficeLineMarkerKind.Stealth => $"M{F(cx)} 0L{F(w)} {F(h)}L{F(cx)} {F(h * 0.75)}L0 {F(h)}Z",
            OfficeLineMarkerKind.Diamond => $"M{F(cx)} 0L{F(w)} {F(cy)}L{F(cx)} {F(h)}L0 {F(cy)}Z",
            OfficeLineMarkerKind.Arrow => $"M{F(cx)} 0L{F(w)} {F(h)}L{F(w * 0.8)} {F(h)}L{F(cx)} {F(h * 0.3)}L{F(w * 0.2)} {F(h)}L0 {F(h)}Z",
            OfficeLineMarkerKind.Oval => $"M{F(cx)} 0C{F(cx + cx * k)} 0 {F(w)} {F(cy - cy * k)} {F(w)} {F(cy)}" +
                $"C{F(w)} {F(cy + cy * k)} {F(cx + cx * k)} {F(h)} {F(cx)} {F(h)}" +
                $"C{F(cx - cx * k)} {F(h)} 0 {F(cy + cy * k)} 0 {F(cy)}" +
                $"C0 {F(cy - cy * k)} {F(cx - cx * k)} 0 {F(cx)} 0Z",
            _ => throw new ArgumentOutOfRangeException(nameof(kind))
        };
    }

    // ODF angles give the gradient direction as (sin a, cos a) in page coordinates; the shared model measures clockwise from +x.
    private static double ToSharedAngle(double nativeDegrees) => Normalize(90 - nativeDegrees);
    private static double ToNativeAngle(double sharedDegrees) => Normalize(90 - sharedDegrees);
    private static double Normalize(double degrees) {
        double result = degrees % 360;
        return result < 0 ? result + 360 : result;
    }

    private static OfficeShapeFill? ToSharedFill(OdfGradientPattern pattern) {
        if (pattern.Border != 0 || pattern.StartIntensity != 1 || pattern.EndIntensity != 1) return null;
        switch (pattern.Style) {
            case OdfGradientStyle.Linear:
                return OfficeShapeFill.LinearGradient(ToSharedAngle(pattern.AngleDegrees),
                    new[] { new OfficeGradientStop(0, pattern.StartColor), new OfficeGradientStop(1, pattern.EndColor) });
            case OdfGradientStyle.Axial:
                return OfficeShapeFill.LinearGradient(ToSharedAngle(pattern.AngleDegrees), new[] {
                    new OfficeGradientStop(0, pattern.EndColor), new OfficeGradientStop(0.5, pattern.StartColor), new OfficeGradientStop(1, pattern.EndColor) });
            case OdfGradientStyle.Radial or OdfGradientStyle.Ellipsoid or OdfGradientStyle.Square or OdfGradientStyle.Rectangular:
                if (pattern.CenterX != 0.5 || pattern.CenterY != 0.5) return null;
                OfficeGradientPathShape path = pattern.Style is OdfGradientStyle.Radial or OdfGradientStyle.Ellipsoid
                    ? OfficeGradientPathShape.Circle : OfficeGradientPathShape.Rectangle;
                // Native interpolation runs from the end color at the center to the start color at the border.
                return OfficeShapeFill.PathGradient(path, new[] { new OfficeGradientStop(0, pattern.EndColor), new OfficeGradientStop(1, pattern.StartColor) });
            default: return null;
        }
    }

    private static OdfGradientPattern ToNativeGradient(OfficeShapeFill fill) {
        IReadOnlyList<OfficeGradientStop> stops = fill.GradientStops;
        if (fill.Kind == OfficeShapeFillKind.LinearGradient) {
            double angle = ToNativeAngle(fill.GradientAngleDegrees);
            if (stops.Count == 2 && stops[0].Offset == 0 && stops[1].Offset == 1)
                return new OdfGradientPattern(OdfGradientStyle.Linear, stops[0].Color, stops[1].Color, angle);
            if (stops.Count == 3 && stops[0].Offset == 0 && stops[1].Offset == 0.5 && stops[2].Offset == 1 && stops[0].Color == stops[2].Color)
                return new OdfGradientPattern(OdfGradientStyle.Axial, stops[1].Color, stops[0].Color, angle);
        } else if (stops.Count == 2 && stops[0].Offset == 0 && stops[1].Offset == 1) {
            OdfGradientStyle style = fill.GradientPath == OfficeGradientPathShape.Circle ? OdfGradientStyle.Radial : OdfGradientStyle.Rectangular;
            return new OdfGradientPattern(style, stops[1].Color, stops[0].Color);
        }
        throw new NotSupportedException("OpenDocument gradients have two colors: use two stops at 0 and 1, or a symmetric three-stop linear gradient.");
    }

    private string CreateSharedGradient(OdfGradientPattern pattern) {
        for (int index = 1; ; index++) {
            string name = SharedDefinitionPrefix + "Gradient_" + index.ToString(CultureInfo.InvariantCulture);
            if (Document.Styles.FindGradient(name) == null) {
                Document.Styles.CreateGradient(name, pattern);
                return name;
            }
        }
    }
}
