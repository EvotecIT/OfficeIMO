namespace OfficeIMO.PowerPoint;

/// <summary>Local glow parameters read from a shape.</summary>
public sealed class PowerPointGlowEffect {
    internal PowerPointGlowEffect(OfficeColor? color,
        OfficeLength radius,
        double opacity) {
        Color = color;
        Radius = radius;
        Opacity = opacity;
    }

    /// <summary>Effect color, or null when the document color cannot be resolved.</summary>
    public OfficeColor? Color { get; }

    /// <summary>Effect radius.</summary>
    public OfficeLength Radius { get; }

    /// <summary>Opacity from zero to one, including the color alpha.</summary>
    public double Opacity { get; }
}
