namespace OfficeIMO.PowerPoint;

/// <summary>Local shadow parameters read from a shape.</summary>
public sealed class PowerPointShadowEffect {
    internal PowerPointShadowEffect(OfficeColor? color,
        OfficeLength blur,
        OfficeLength distance,
        double angleDegrees,
        double opacity,
        bool rotateWithShape) {
        Color = color;
        Blur = blur;
        Distance = distance;
        AngleDegrees = angleDegrees;
        Opacity = opacity;
        RotateWithShape = rotateWithShape;
    }

    /// <summary>Effect color, or null when the document color cannot be resolved.</summary>
    public OfficeColor? Color { get; }

    /// <summary>Blur radius.</summary>
    public OfficeLength Blur { get; }

    /// <summary>Offset from the shape.</summary>
    public OfficeLength Distance { get; }

    /// <summary>Shadow angle in degrees.</summary>
    public double AngleDegrees { get; }

    /// <summary>Opacity from zero to one, including the color alpha.</summary>
    public double Opacity { get; }

    /// <summary>Whether the effect rotates with the shape.</summary>
    public bool RotateWithShape { get; }
}
