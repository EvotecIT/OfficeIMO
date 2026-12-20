namespace OfficeIMO.PowerPoint;

/// <summary>Local blur parameters read from a shape.</summary>
public sealed class PowerPointBlurEffect {
    internal PowerPointBlurEffect(OfficeLength radius,
        bool grow) {
        Radius = radius;
        Grow = grow;
    }

    /// <summary>Effect radius.</summary>
    public OfficeLength Radius { get; }

    /// <summary>Whether the blur extends beyond the shape.</summary>
    public bool Grow { get; }
}
