namespace OfficeIMO.Drawing;

/// <summary>
/// Dependency-free shadow intent for reusable drawing shapes.
/// Positive Y offsets move the shadow down in the shape's local top-left coordinate space.
/// </summary>
/// <remarks>
/// This is a renderer primitive. Its numbers are unit-free values in the drawing's local path space, which the owning
/// <see cref="OfficeDrawing"/> maps to output; document models use <see cref="OfficeLength"/> instead.
/// </remarks>
public sealed class OfficeShadow {
    private readonly double _spreadRadius;

    /// <summary>Shadow color.</summary>
    public OfficeColor Color { get; }

    /// <summary>Shadow opacity from 0.0 to 1.0.</summary>
    public double Opacity { get; }

    /// <summary>Horizontal shadow offset in the caller's layout unit.</summary>
    public double OffsetX { get; }

    /// <summary>Vertical shadow offset in the caller's layout unit.</summary>
    public double OffsetY { get; }

    /// <summary>Approximate blur radius in the caller's layout unit.</summary>
    public double BlurRadius { get; }

    /// <summary>
    /// Distance the shadow grows beyond the shape on every side before it is blurred, in the caller's layout unit.
    /// A negative value makes the shadow of a rectangle, rounded rectangle or ellipse without a clip smaller, and the shadow of an outline without a fill
    /// narrower; other shapes only grow.
    /// </summary>
    public double SpreadRadius {
        get => _spreadRadius;
        init {
            ValidateFinite(value, nameof(SpreadRadius));
            _spreadRadius = value;
        }
    }

    /// <summary>Creates a shadow descriptor.</summary>
    public OfficeShadow(OfficeColor color, double opacity, double offsetX, double offsetY, double blurRadius = 0D) {
        ValidateOpacity(opacity, nameof(opacity));
        ValidateFinite(offsetX, nameof(offsetX));
        ValidateFinite(offsetY, nameof(offsetY));
        ValidateNonNegativeFinite(blurRadius, nameof(blurRadius));

        Color = color;
        Opacity = opacity;
        OffsetX = offsetX;
        OffsetY = offsetY;
        BlurRadius = blurRadius;
    }

    /// <summary>Creates a detached copy with the same values, spread included.</summary>
    public OfficeShadow Clone() => new OfficeShadow(Color, Opacity, OffsetX, OffsetY, BlurRadius) { SpreadRadius = SpreadRadius };

    internal OfficeShadow WithColor(OfficeColor color) => new OfficeShadow(color, Opacity, OffsetX, OffsetY, BlurRadius) { SpreadRadius = SpreadRadius };

    private static void ValidateOpacity(double value, string paramName) {
        if (double.IsNaN(value) || double.IsInfinity(value) || value < 0D || value > 1D) {
            throw new ArgumentOutOfRangeException(paramName, "Shadow opacity must be a finite number between 0 and 1.");
        }
    }

    private static void ValidateFinite(double value, string paramName) {
        if (double.IsNaN(value) || double.IsInfinity(value)) {
            throw new ArgumentOutOfRangeException(paramName, "Shadow offsets and spread must be finite numbers.");
        }
    }

    private static void ValidateNonNegativeFinite(double value, string paramName) {
        if (double.IsNaN(value) || double.IsInfinity(value) || value < 0D) {
            throw new ArgumentOutOfRangeException(paramName, "Shadow blur radius must be a finite non-negative number.");
        }
    }
}
