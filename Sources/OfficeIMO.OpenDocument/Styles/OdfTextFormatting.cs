namespace OfficeIMO.OpenDocument;

/// <summary>Native ODF text-decoration line styles.</summary>
internal enum OdfTextDecorationStyle {
    /// <summary>No decoration line.</summary>
    None,
    /// <summary>Solid line.</summary>
    Solid,
    /// <summary>Dotted line.</summary>
    Dotted,
    /// <summary>Dashed line.</summary>
    Dash,
    /// <summary>Long-dashed line.</summary>
    LongDash,
    /// <summary>Alternating dot and dash line.</summary>
    DotDash,
    /// <summary>Alternating two dots and a dash line.</summary>
    DotDotDash,
    /// <summary>Wavy line.</summary>
    Wave
}

/// <summary>Native ODF text-decoration line counts.</summary>
internal enum OdfTextDecorationType {
    /// <summary>No decoration.</summary>
    None,
    /// <summary>Single decoration line.</summary>
    Single,
    /// <summary>Double decoration line.</summary>
    Double
}
