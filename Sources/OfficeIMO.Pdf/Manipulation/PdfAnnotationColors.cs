using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

/// <summary>Converts between annotation color arrays (/C and /IC) and <see cref="OfficeColor"/>.</summary>
internal static class PdfAnnotationColors {
    /// <summary>Reads stored components: one is gray, three are RGB, four are CMYK. Any other count has no color.</summary>
    internal static OfficeColor? FromComponents(IReadOnlyList<double> components) => components.Count switch {
        1 => OfficeColor.FromNormalizedRgb(Clamp(components[0]), Clamp(components[0]), Clamp(components[0])),
        3 => OfficeColor.FromNormalizedRgb(Clamp(components[0]), Clamp(components[1]), Clamp(components[2])),
        4 => OfficeColorSpaceConverter.FromCmyk(components[0], components[1], components[2], components[3]),
        _ => null
    };

    internal static double[] ToComponents(OfficeColor color) {
        (double red, double green, double blue) = PdfThemeColors.Literal(color).ToNormalizedRgb();
        return new[] { red, green, blue };
    }

    internal static PdfArray ToArray(OfficeColor color) {
        var array = new PdfArray();
        foreach (double component in ToComponents(color)) array.Items.Add(new PdfNumber(component));
        return array;
    }

    /// <summary>Annotation color arrays have no alpha, so a transparent color is refused instead of being painted opaque.</summary>
    internal static void RequireOpaque(OfficeColor? color, string name) {
        if (color is { } value && PdfThemeColors.Literal(value).A != byte.MaxValue) {
            throw new ArgumentException("Annotation colors must be opaque. Set the annotation opacity for transparency.", name);
        }
    }

    private static double Clamp(double value) => value > 0D ? Math.Min(value, 1D) : 0D;
}
