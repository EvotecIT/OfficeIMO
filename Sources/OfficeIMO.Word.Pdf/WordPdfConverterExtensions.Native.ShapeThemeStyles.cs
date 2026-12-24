using OfficeIMO.Drawing;
using static OfficeIMO.Word.OpenXml.WordXml;

namespace OfficeIMO.Word.Pdf;

public static partial class WordPdfConverterExtensions {
    /// <summary>
    /// Fills a shape that names no fill of its own from its style reference: the theme's fill at that index, painted in
    /// the color of the reference.
    /// </summary>
    private static bool TryApplyNativeShapeThemeFill(OfficeShape shape, OfficeXmlNode wpsShape, OfficeXmlNode properties,
        IReadOnlyDictionary<string, OfficeColor> themeColors) {
        if (properties.Elements().Any(child => child.Is(A, "gradFill") || child.Is(A, "blipFill") || child.Is(A, "pattFill") || child.Is(A, "grpFill"))) return false;
        OfficeXmlNode reference = wpsShape.Child(Wps, "style").Child(A, "fillRef");
        if (ParseUInt32(reference.Attr("idx")) is not { } index || index == 0U) return false;
        IReadOnlyDictionary<string, OfficeColor> colors = AddNativeShapePlaceholderColor(reference, themeColors);
        // Indexes above 1000 name the theme's background fills.
        OfficeXmlNode fill = GetNativeThemeFormat(wpsShape, index >= 1001U ? "bgFillStyleLst" : "fillStyleLst", index % 1000U);
        // The reference then paints nothing.
        if (fill.Is(A, "noFill")) return true;
        if (fill.Is(A, "gradFill") && TryReadNativeDrawingGradient(fill, out OfficeLinearGradient? gradient, colors)) {
            shape.FillGradient = gradient;
            return true;
        }
        if (!TryGetNativeDrawingColor(fill.Is(A, "solidFill") ? fill : reference, out OfficeColor color, colors)) return false;
        shape.FillColor = color;
        return true;
    }

    /// <summary>The theme line a shape's style reference names, for an outline that sets no color of its own.</summary>
    private static bool TryGetNativeShapeThemeOutline(OfficeXmlNode wpsShape, OfficeXmlNode outline,
        IReadOnlyDictionary<string, OfficeColor> themeColors, out OfficeColor color, out double width, out bool noFill) {
        color = default;
        noFill = false;
        width = 0D;
        if (outline.Elements().Any(child => child.Is(A, "gradFill") || child.Is(A, "pattFill"))) return false;
        OfficeXmlNode reference = wpsShape.Child(Wps, "style").Child(A, "lnRef");
        if (ParseUInt32(reference.Attr("idx")) is not { } index || index == 0U) return false;
        IReadOnlyDictionary<string, OfficeColor> colors = AddNativeShapePlaceholderColor(reference, themeColors);
        OfficeXmlNode line = GetNativeThemeFormat(wpsShape, "lnStyleLst", index);
        if (line.Child(A, "noFill").Exists) {
            noFill = true;
            return false;
        }
        OfficeXmlNode fill = line.Child(A, "solidFill");
        if (!TryGetNativeDrawingColor(fill.Exists ? fill : reference, out color, colors)) return false;
        width = (line.Int64Attr("w") ?? 9525L) / 12700D;
        return true;
    }

    /// <summary>Theme formats paint their placeholder color, <c>phClr</c>, in the color the reference carries.</summary>
    private static IReadOnlyDictionary<string, OfficeColor> AddNativeShapePlaceholderColor(OfficeXmlNode reference,
        IReadOnlyDictionary<string, OfficeColor> themeColors) {
        if (!TryGetNativeDrawingColor(reference, out OfficeColor color, themeColors)) return themeColors;
        var colors = themeColors.ToDictionary(entry => entry.Key, entry => entry.Value, StringComparer.Ordinal);
        colors["phClr"] = color;
        return colors;
    }

    private static OfficeXmlNode GetNativeThemeFormat(OfficeXmlNode element, string list, uint index) =>
        index == 0U ? default : element.PackageThemeNode().Child(A, "themeElements").Child(A, "fmtScheme").Child(A, list)
            .Elements().ElementAtOrDefault((int)Math.Min(index - 1U, int.MaxValue));
}
