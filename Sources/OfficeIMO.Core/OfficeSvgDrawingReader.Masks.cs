using System.Xml.Linq;

namespace OfficeIMO.Drawing;

public static partial class OfficeSvgDrawingReader {
    private static bool UsesObjectMaskUnits(string? maskValue, SvgElementReferenceRegistry references) {
        if (!references.TryEnterLocal(maskValue, out string maskId, out XElement? mask)) return false;
        try {
            return mask != null && mask.Name.LocalName.Equals("mask", StringComparison.OrdinalIgnoreCase)
                && (IsObjectUnit(mask, "maskUnits", true) || IsObjectUnit(mask, "maskContentUnits", false));
        } finally {
            references.Exit(maskId);
        }
    }

    // Unknown values keep the default of their attribute.
    private static bool IsObjectUnit(XElement mask, string attribute, bool objectByDefault) =>
        mask.Attribute(attribute)?.Value.Trim() switch {
            { } value when value.Equals("userSpaceOnUse", StringComparison.OrdinalIgnoreCase) => false,
            { } value when value.Equals("objectBoundingBox", StringComparison.OrdinalIgnoreCase) => true,
            _ => objectByDefault
        };

    /// <summary>
    /// Draws the mask of an element. <paramref name="content"/> is the drawn element, which masks measured in units of
    /// the object take their size from.
    /// </summary>
    private static OfficeDrawingSoftMask? ResolveSvgMask(
        XElement element,
        OfficeDrawing? content,
        double width,
        double height,
        OfficeFontFaceCollection fonts,
        SvgPaintServerRegistry paintServers,
        SvgElementReferenceRegistry references,
        OfficeTransform transform,
        double viewX,
        double viewY,
        int maximumElements,
        double maximumViewportDimension,
        double maximumViewportPixels,
        int depth,
        ref int visited,
        ref int pathCommands,
        ref bool pathCommandLimitExceeded,
        ref int unsupported) {
        string? reference = ReadPresentationProperty(element, "mask");
        if (!references.TryEnterLocal(reference, out string maskId, out XElement? mask)) {
            if (!references.IsMissingLocal(reference, "mask")) unsupported++;
            return null;
        }
        try {
            if (mask == null || !mask.Name.LocalName.Equals("mask", StringComparison.OrdinalIgnoreCase)) {
                return null;
            }
            bool objectRegion = IsObjectUnit(mask, "maskUnits", true), objectContent = IsObjectUnit(mask, "maskContentUnits", false);
            SvgInteractiveBounds bounds = default;
            if (objectRegion || objectContent) {
                if (content == null || !transform.TryInvert(out OfficeTransform inverse)
                    || !TryGetSvgFilterGeometryBounds(content.Elements, out bounds, inverse)) return null;
            }

            double regionX, regionY, regionWidth, regionHeight;
            if (!(objectRegion
                    ? TryResolveObjectMaskRegion(mask, bounds, out regionX, out regionY, out regionWidth, out regionHeight)
                    : TryResolveUserSpaceMaskRegion(mask, width, height, viewX, viewY, out regionX, out regionY, out regionWidth, out regionHeight))) {
                unsupported++;
                return null;
            }

            var maskContent = new OfficeDrawing(width, height);
            maskContent.Fonts.AddRange(fonts);
            SvgPaintContext maskStyle = ResolveDefinitionPaintContext(mask, paintServers, ref unsupported);
            OfficeTransform units = objectContent
                ? OfficeTransform.Scale(bounds.Right - bounds.Left, bounds.Bottom - bounds.Top)
                    .Then(OfficeTransform.Translate(bounds.Left, bounds.Top)).Then(transform)
                : transform;
            double originX = objectContent ? 0D : viewX, originY = objectContent ? 0D : viewY;
            AddChildren(objectContent ? references.GetObjectUnitContent(mask) : mask, maskContent, maskStyle, paintServers, references, units, originX, originY,
                maximumElements, maximumViewportDimension, maximumViewportPixels, depth + 1,
                ref visited, ref pathCommands, ref pathCommandLimitExceeded, ref unsupported);
            OfficeDrawing maskDrawing = ClipMaskToRegion(maskContent, regionX, regionY, regionWidth, regionHeight, transform);
            string[]? maskModes = ReadPresentationProperty(element, "mask-mode", styleOnly: true)?.Split(',').Select(value => value.Trim().ToLowerInvariant()).ToArray();
            string? maskMode = maskModes?.All(value => value is "alpha" or "luminance" or "match-source") == true ? maskModes[0] : null;
            if (maskMode is null or "match-source") {
                maskMode = ReadPresentationProperty(mask, "mask-type")?.Trim();
            }
            OfficeSoftMaskMode mode = maskMode?.Equals("alpha", StringComparison.OrdinalIgnoreCase) == true
                ? OfficeSoftMaskMode.Alpha
                : OfficeSoftMaskMode.Luminosity;
            return new OfficeDrawingSoftMask(maskDrawing, mode);
        } finally {
            references.Exit(maskId);
        }
    }

    private static readonly string[] MaskContentLengths = {
        "x", "y", "width", "height", "cx", "cy", "r", "rx", "ry", "x1", "y1", "x2", "y2", "stroke-width"
    };

    /// <summary>Writes percentages of mask content in object units as fractions, since they are relative to a box of one by one.</summary>
    private static void NormalizeObjectPercentages(XElement parent, int depth) {
        if (depth > MaximumSvgNestingDepth) return;
        foreach (XElement element in parent.Elements()) {
            foreach (string name in MaskContentLengths) {
                if (element.Attribute(name) is { } length && length.Value.IndexOf('%') >= 0
                    && TryViewportLength(length.Value, 1D, out double value, out bool percentage) && percentage)
                    length.Value = value.ToString("R", System.Globalization.CultureInfo.InvariantCulture);
            }
            // Other containers have a viewport or units of their own.
            if (element.Name.LocalName.ToLowerInvariant() is "g" or "a" or "switch") NormalizeObjectPercentages(element, depth + 1);
        }
    }

    /// <summary>
    /// Writes percentages of a view box as lengths, so they scale with the lengths around them. This is needed before a view
    /// box beyond the limits is scaled down and for the content of patterns.
    /// </summary>
    private static void ResolveSvgViewPercentages(XElement parent, double width, double height, int depth) {
        // Deeper elements are not drawn either.
        if (depth > MaximumSvgNestingDepth || !HasStackForSvgLevel()) return;
        foreach (XElement element in parent.Elements()) {
            string name = element.Name.LocalName;
            bool viewport = name is "svg" or "symbol";
            string? units = name switch {
                "linearGradient" or "radialGradient" => "gradientUnits",
                "pattern" => "patternUnits",
                "mask" => "maskUnits",
                "filter" => "filterUnits",
                _ => null
            };
            if (units == null || element.Attribute(units)?.Value.Trim() == "userSpaceOnUse") {
                foreach (string length in new[] { "x", "y", "width", "height", "cx", "cy", "r", "rx", "ry", "fx", "fy", "fr", "x1", "y1", "x2", "y2", "dx", "dy" }) {
                    double basis = length is "r" or "fr" ? NormalizedSvgDiagonal(width, height)
                        : length is "y" or "height" or "cy" or "ry" or "fy" or "y1" or "y2" or "dy" ? height : width;
                    if (element.Attribute(length) is { } attribute && attribute.Value.IndexOf('%') >= 0
                        && TryViewportLength(attribute.Value, basis, out double value, out bool percentage) && percentage)
                        attribute.Value = value.ToString("R", System.Globalization.CultureInfo.InvariantCulture);
                }
                // A viewport without a size fills the one around it.
                if (viewport && element.Attribute("width") == null) element.SetAttributeValue("width", width.ToString("R", System.Globalization.CultureInfo.InvariantCulture));
                if (viewport && element.Attribute("height") == null) element.SetAttributeValue("height", height.ToString("R", System.Globalization.CultureInfo.InvariantCulture));
            }
            // The content of these has a viewport of its own.
            if (!viewport && name is not "marker" && (name != "pattern" || element.Attribute("viewBox") == null)) ResolveSvgViewPercentages(element, width, height, depth + 1);
        }
    }

    private static bool TryResolveObjectMaskRegion(XElement mask, SvgInteractiveBounds bounds,
        out double x, out double y, out double width, out double height) {
        double objectWidth = bounds.Right - bounds.Left, objectHeight = bounds.Bottom - bounds.Top;
        bool valid = TryFraction("x", -0.1D, out x) & TryFraction("y", -0.1D, out y)
            & TryFraction("width", 1.2D, out width) & TryFraction("height", 1.2D, out height);
        x = bounds.Left + x * objectWidth;
        y = bounds.Top + y * objectHeight;
        width *= objectWidth;
        height *= objectHeight;
        return valid && width > 0D && height > 0D;

        bool TryFraction(string name, double fallback, out double value) {
            value = fallback;
            return mask.Attribute(name) is not { } attribute || TryViewportLength(attribute.Value, 1D, out value, out _);
        }
    }

    private static bool TryResolveUserSpaceMaskRegion(
        XElement maskElement,
        double width,
        double height,
        double viewX,
        double viewY,
        out double x,
        out double y,
        out double regionWidth,
        out double regionHeight) {
        x = viewX - width * 0.1D;
        y = viewY - height * 0.1D;
        regionWidth = width * 1.2D;
        regionHeight = height * 1.2D;
        if (maskElement.Attribute("x") != null) {
            if (!TryViewportLength(maskElement.Attribute("x")!.Value, width, out x, out bool percentage)) return false;
            if (percentage) x += viewX;
        }
        if (maskElement.Attribute("y") != null) {
            if (!TryViewportLength(maskElement.Attribute("y")!.Value, height, out y, out bool percentage)) return false;
            if (percentage) y += viewY;
        }
        if (maskElement.Attribute("width") != null
            && !TryViewportLength(maskElement.Attribute("width")!.Value, width, out regionWidth, out _)) return false;
        if (maskElement.Attribute("height") != null
            && !TryViewportLength(maskElement.Attribute("height")!.Value, height, out regionHeight, out _)) return false;

        x -= viewX;
        y -= viewY;
        return regionWidth > 0D && regionHeight > 0D;
    }
}
