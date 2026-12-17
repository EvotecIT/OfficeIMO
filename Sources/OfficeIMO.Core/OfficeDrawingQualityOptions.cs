namespace OfficeIMO.Drawing;

/// <summary>
/// Options for shared drawing quality checks.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed class OfficeDrawingQualityOptions {
    private double _boundsTolerance = 0.01D;
    private double _overlapTolerance = 0.01D;

    /// <summary>Allowed canvas-bound overflow in drawing units.</summary>
    public double BoundsTolerance {
        get => _boundsTolerance;
        set => _boundsTolerance = ValidateFiniteNonNegative(value, nameof(value));
    }

    /// <summary>Allowed text-box overlap in drawing units.</summary>
    public double OverlapTolerance {
        get => _overlapTolerance;
        set => _overlapTolerance = ValidateFiniteNonNegative(value, nameof(value));
    }

    /// <summary>Whether text-box overlap diagnostics are emitted.</summary>
    public bool DetectTextOverlap { get; set; } = true;

    private static double ValidateFiniteNonNegative(double value, string paramName) {
        if (double.IsNaN(value) || double.IsInfinity(value) || value < 0D) {
            throw new ArgumentOutOfRangeException(paramName, "Drawing quality tolerances must be finite non-negative numbers.");
        }

        return value;
    }
}
