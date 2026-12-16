namespace OfficeIMO.Drawing;

/// <summary>
/// Shared stroke dash style that OfficeIMO packages can map into their own drawing formats.
/// </summary>
public enum OfficeStrokeDashStyle {
    /// <summary>Continuous stroke.</summary>
    Solid,

    /// <summary>Dashed stroke.</summary>
    Dash,

    /// <summary>Dotted stroke.</summary>
    Dot,

    /// <summary>Alternating dash and dot stroke.</summary>
    DashDot,

    /// <summary>Alternating dash and two dot stroke.</summary>
    DashDotDot,

    /// <summary>Long dashes (DrawingML <c>lgDash</c>).</summary>
    LongDash,

    /// <summary>Alternating long dash and dot (DrawingML <c>lgDashDot</c>).</summary>
    LongDashDot,

    /// <summary>A long dash after every two dots (DrawingML <c>lgDashDotDot</c>).</summary>
    LongDashDotDot,

    /// <summary>Short dashes with short gaps (DrawingML <c>sysDash</c>).</summary>
    SystemDash,

    /// <summary>Dots with short gaps (DrawingML <c>sysDot</c>).</summary>
    SystemDot,

    /// <summary>Alternating short dash and dot (DrawingML <c>sysDashDot</c>).</summary>
    SystemDashDot,

    /// <summary>A short dash after every two dots (DrawingML <c>sysDashDotDot</c>).</summary>
    SystemDashDotDot
}
