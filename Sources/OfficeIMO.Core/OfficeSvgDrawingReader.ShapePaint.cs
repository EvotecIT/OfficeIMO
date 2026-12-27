using System.Globalization;
using System.Xml.Linq;

namespace OfficeIMO.Drawing;

public static partial class OfficeSvgDrawingReader {
    private static readonly string[] ShapeGeometryLengths = {
        "x", "y", "width", "height", "cx", "cy", "r", "rx", "ry", "x1", "y1", "x2", "y2"
    };

    /// <summary>Returns the shape with the lengths that depend on the font or the viewport in user units.</summary>
    private static XElement ResolveRelativeShapeLengths(XElement element, in SvgPaintContext style, double viewportWidth, double viewportHeight) {
        XElement resolved = element;
        foreach (string name in ShapeGeometryLengths) {
            string? value = element.Attribute(name)?.Value.Trim();
            if (string.IsNullOrEmpty(value) || !char.IsLetter(value![value.Length - 1]) || TrySvgLength(value, out _)
                || !TryRelativeSvgLength(value, style.FontSize, style.RootFontSize, viewportWidth, viewportHeight, out double length)) continue;
            if (ReferenceEquals(resolved, element)) resolved = new XElement(element);
            resolved.SetAttributeValue(name, length.ToString("R", CultureInfo.InvariantCulture));
        }
        return resolved;
    }

    private static bool TryRelativeSvgLength(string value, double fontSize, double rootFontSize, double viewportWidth, double viewportHeight, out double length) {
        const double NormalLineHeight = 1.15D;
        length = 0D;
        int unit = value.Length;
        while (unit > 0 && char.IsLetter(value[unit - 1])) unit--;
        double scale = value.Substring(unit).ToLowerInvariant() switch {
            "em" or "ic" => fontSize,
            "ex" => fontSize * 0.52D,
            "ch" => fontSize * 0.556D,
            "lh" => fontSize * NormalLineHeight,
            "rem" => rootFontSize,
            "rlh" => rootFontSize * NormalLineHeight,
            "vw" or "vi" => viewportWidth / 100D,
            "vh" or "vb" => viewportHeight / 100D,
            "vmin" => Math.Min(viewportWidth, viewportHeight) / 100D,
            "vmax" => Math.Max(viewportWidth, viewportHeight) / 100D,
            _ => double.NaN
        };
        if (double.IsNaN(scale) || !OfficeCssNumber.TryParse(value.Substring(0, unit), out double number)) return false;
        length = number * scale;
        return !double.IsNaN(length) && !double.IsInfinity(length);
    }

    /// <summary>Dashes count in the length that the author gives the outline.</summary>
    private static void ScaleDashesToPathLength(XElement element, OfficeShape shape) {
        if (shape.StrokeDashArray.Count == 0 || !TrySvgLength(element.Attribute("pathLength")?.Value, out double authored) || authored < 0D) return;
        if (authored == 0D) {
            shape.SetStrokeDashArray(null);
            shape.StrokeDashStyle = OfficeStrokeDashStyle.Solid;
            return;
        }
        double length = 0D;
        foreach (OfficeFlattenedPathContour contour in GetStrokeContours(shape)) {
            for (int index = contour.Closed ? 0 : 1; index < contour.Points.Count; index++) {
                OfficePoint start = contour.Points[index == 0 ? contour.Points.Count - 1 : index - 1], end = contour.Points[index];
                length += Math.Sqrt((end.X - start.X) * (end.X - start.X) + (end.Y - start.Y) * (end.Y - start.Y));
            }
        }
        double scale = length / authored;
        if (!(scale > 0D) || double.IsInfinity(scale)) return;
        double[] dashes = shape.StrokeDashArray.Select(dash => dash * scale).ToArray();
        double offset = shape.StrokeDashOffset * scale;
        if (dashes.Any(double.IsInfinity) || double.IsInfinity(offset)) return;
        if (dashes.Any(dash => dash > 0D)) {
            shape.SetStrokeDashArray(dashes, offset);
        } else {
            // Dashes too short for a number cannot be told from a line.
            shape.SetStrokeDashArray(null);
            shape.StrokeDashStyle = OfficeStrokeDashStyle.Solid;
        }
    }

    /// <summary>A shape without a width or a height has no box for a gradient or pattern, so its fallback color paints it.</summary>
    private static void ReplaceBoxPaintOnFlatShape(OfficeShape shape, ref SvgPaintContext style, SvgPaintServerRegistry paintServers) {
        if (!IsFlatSvgShape(shape)) return;
        bool NeedsBox(OfficeLinearGradient? linear, OfficeRadialGradient? radial, SvgGradientDefinition? deferred, XElement? pattern) =>
            linear != null || radial != null || deferred is { UserSpaceOnUse: false } ||
            pattern != null && FindSvgAttribute(paintServers.GetReferenceChain(pattern), "patternUnits")?.Trim() != "userSpaceOnUse";
        if (NeedsBox(style.FillGradient, style.FillRadialGradient, style.FillDeferredGradient, style.FillPatternAnchor == null ? style.FillPattern : null)) {
            style.SetFill(style.FillFallback.HasValue ? new SvgResolvedPaint(style.FillFallback.Value) : default);
        }
        if (NeedsBox(style.StrokeGradient, style.StrokeRadialGradient, style.StrokeDeferredGradient, style.StrokePatternAnchor == null ? style.StrokePattern : null)) {
            style.SetStroke(style.StrokeFallback.HasValue ? new SvgResolvedPaint(style.StrokeFallback.Value) : default);
        }
        ApplyPaint(shape, style);
    }

    private static bool IsFlatSvgShape(OfficeShape shape) {
        double minX = double.PositiveInfinity, minY = double.PositiveInfinity, maxX = double.NegativeInfinity, maxY = double.NegativeInfinity;
        if (shape.Kind == OfficeShapeKind.Path) {
            int count = shape.PathCommands.Count;
            // The moves at the end only give a flat path an extent.
            while (count > 1 && shape.PathCommands[count - 1].Kind == OfficePathCommandKind.MoveTo) count--;
            for (int index = 0; index < count; index++) IncludeCommandBounds(shape.PathCommands[index], ref minX, ref minY, ref maxX, ref maxY);
        } else if (shape.Points.Count > 0) {
            foreach (OfficePoint point in shape.Points) IncludeCommandBounds(OfficePathCommand.MoveTo(point), ref minX, ref minY, ref maxX, ref maxY);
        } else {
            return shape.Width <= 0D || shape.Height <= 0D;
        }
        return IsFlatSvgExtent(minX, maxX) || IsFlatSvgExtent(minY, maxY);
    }

    /// <summary>Whether two coordinates only differ by the rounding of their calculation.</summary>
    private static bool IsFlatSvgExtent(double minimum, double maximum) =>
        maximum - minimum <= Math.Max(Math.Abs(minimum), Math.Abs(maximum)) * 1E-12D;

    /// <summary>The color after a paint server reference.</summary>
    private static OfficeColor? ReadPaintFallback(string value, OfficeColor currentColor) {
        int close = value.StartsWith("url(", StringComparison.OrdinalIgnoreCase) ? value.IndexOf(')') : -1;
        if (close < 0) return null;
        string fallback = value.Substring(close + 1).Trim();
        if (fallback.Equals("currentcolor", StringComparison.OrdinalIgnoreCase)) return currentColor;
        return fallback.Length > 0 && OfficeColor.TryParse(fallback, OfficeColorSyntax.Css, out OfficeColor color) ? color : null;
    }

    /// <summary>Reads the order of fill, stroke and markers. The parts that are not named follow in their usual order.</summary>
    private static bool TryParsePaintOrder(string value, out string? order) {
        order = null;
        string result = string.Empty;
        foreach (string token in value.Split(new[] { ' ', '\t', '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries)) {
            string part = token.ToLowerInvariant() switch { "fill" => "f", "stroke" => "s", "markers" => "m", "normal" => "n", _ => string.Empty };
            if (part.Length == 0 || result.Contains(part)) return false;
            result += part;
        }
        if (result.Length == 0 || result.Contains("n")) return result == "n";
        foreach (string part in new[] { "f", "s", "m" }) if (!result.Contains(part)) result += part;
        if (result != "fsm") order = result;
        return true;
    }

    /// <summary>Paints the fill, the stroke and the markers of a shape in the order of its paint-order property.</summary>
    private static void AddOrderedSvgPaint(OfficeDrawing target, OfficeDrawingShape shape, OfficeDrawing? fillLayer, OfficeDrawing? strokeLayer, OfficeDrawing? markerLayer, string? order) {
        void AddLayer(OfficeDrawing? layer) {
            if (layer != null) target.AddEffectDrawing(layer, OfficeTransform.Identity);
        }
        void AddMarkers() {
            if (markerLayer == null) return;
            AddLayer(markerLayer);
            ((OfficeDrawingEffectGroup)target.Elements[target.Elements.Count - 1]).IsSvgMarkerPaint = true;
        }
        if (order == null) {
            AddLayer(fillLayer);
            target.AddShapeForClippedRendering(shape.Shape, shape.X, shape.Y);
            AddLayer(strokeLayer);
            AddMarkers();
            return;
        }
        foreach (char part in order) {
            if (part == 'm') {
                AddMarkers();
                continue;
            }
            OfficeShape single = shape.Shape.Clone();
            if (part == 'f') {
                AddLayer(fillLayer);
                single.StrokeColor = null;
                single.StrokeGradient = null;
                single.StrokeRadialGradient = null;
            } else {
                single.FillColor = null;
                single.FillGradient = null;
                single.FillRadialGradient = null;
            }
            target.AddShapeForClippedRendering(single, shape.X, shape.Y);
            if (part == 's') AddLayer(strokeLayer);
        }
    }
}
