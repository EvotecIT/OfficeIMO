using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

/// <summary>
/// Turns theme color roles into the literal colors a PDF stores. The theme is set once around a write or an edit, so the
/// many places that emit a color need only ask for its literal value. Without one, roles use <see cref="OfficeTheme.Default"/>.
/// </summary>
internal static class PdfThemeColors {
    private static readonly AsyncLocal<OfficeTheme?> Active = new();

    /// <summary>Uses <paramref name="theme"/> until the scope ends. A null theme keeps the one an enclosing write or edit set.</summary>
    internal static Scope Use(OfficeTheme? theme) {
        OfficeTheme? previous = Active.Value;
        if (theme is not null) Active.Value = theme;
        return new Scope(previous);
    }

    internal static OfficeColor Literal(OfficeColor color) =>
        color.IsThemeRole ? color.Resolve(Active.Value ?? OfficeTheme.Default) : color;

    internal static (double R, double G, double B) Rgb(OfficeColor color) => Literal(color).ToNormalizedRgb();

    internal static IReadOnlyList<OfficeGradientStop> Literal(IReadOnlyList<OfficeGradientStop> stops) =>
        stops.Any(static stop => stop.Color.IsThemeRole)
            ? stops.Select(static stop => new OfficeGradientStop(stop.Offset, Literal(stop.Color))).ToArray()
            : stops;

    /// <summary>Returns the shape with a literal shadow and glow color, for the shared effect renderers that read them.</summary>
    internal static OfficeShape WithLiteralEffects(OfficeShape shape) {
        bool shadowRole = shape.Shadow?.Color.IsThemeRole == true;
        bool glowRole = shape.Glow?.Color.IsThemeRole == true;
        if (!shadowRole && !glowRole) return shape;
        OfficeShape copy = shape.Clone();
        if (shadowRole) {
            OfficeShadow shadow = shape.Shadow!;
            copy.Shadow = new OfficeShadow(Literal(shadow.Color), shadow.Opacity, shadow.OffsetX, shadow.OffsetY, shadow.BlurRadius);
        }
        if (glowRole) copy.Glow = new OfficeGlow(Literal(shape.Glow!.Color), shape.Glow.Opacity, shape.Glow.Radius);
        return copy;
    }

    internal readonly struct Scope : IDisposable {
        private readonly OfficeTheme? _previous;

        internal Scope(OfficeTheme? previous) => _previous = previous;

        public void Dispose() => Active.Value = _previous;
    }
}
