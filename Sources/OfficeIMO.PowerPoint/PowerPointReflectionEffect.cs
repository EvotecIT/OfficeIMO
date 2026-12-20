namespace OfficeIMO.PowerPoint;

/// <summary>Local reflection parameters read from a shape.</summary>
public sealed class PowerPointReflectionEffect {
    internal PowerPointReflectionEffect(OfficeLength blur,
        OfficeLength distance,
        double directionDegrees,
        double fadeDirectionDegrees,
        double startOpacityPercent,
        double endOpacityPercent,
        double startPositionPercent,
        double endPositionPercent,
        PowerPointRectangleAlignment alignment,
        bool rotateWithShape) {
        Blur = blur;
        Distance = distance;
        DirectionDegrees = directionDegrees;
        FadeDirectionDegrees = fadeDirectionDegrees;
        StartOpacityPercent = startOpacityPercent;
        EndOpacityPercent = endOpacityPercent;
        StartPositionPercent = startPositionPercent;
        EndPositionPercent = endPositionPercent;
        Alignment = alignment;
        RotateWithShape = rotateWithShape;
    }

    /// <summary>Blur radius.</summary>
    public OfficeLength Blur { get; }

    /// <summary>Offset from the shape.</summary>
    public OfficeLength Distance { get; }

    /// <summary>Reflection direction in degrees.</summary>
    public double DirectionDegrees { get; }

    /// <summary>Fade direction in degrees.</summary>
    public double FadeDirectionDegrees { get; }

    /// <summary>Opacity at the start of the fade, from zero to 100.</summary>
    public double StartOpacityPercent { get; }

    /// <summary>Opacity at the end of the fade, from zero to 100.</summary>
    public double EndOpacityPercent { get; }

    /// <summary>Start of the fade, from zero to 100.</summary>
    public double StartPositionPercent { get; }

    /// <summary>End of the fade, from zero to 100.</summary>
    public double EndPositionPercent { get; }

    /// <summary>Alignment relative to the shape.</summary>
    public PowerPointRectangleAlignment Alignment { get; }

    /// <summary>Whether the effect rotates with the shape.</summary>
    public bool RotateWithShape { get; }
}
