namespace OfficeIMO.Pdf;

/// <summary>
/// Border style of a form field or annotation, stored as the <c>/S</c> entry of its <c>/BS</c> border dictionary.
/// </summary>
public enum PdfBorderStyle {
    /// <summary>Solid border.</summary>
    Solid,

    /// <summary>Dashed border. Uses the dash pattern of the field style or annotation options when one is set.</summary>
    Dashed,

    /// <summary>Beveled border with highlighted top and left edges.</summary>
    Beveled,

    /// <summary>Inset border with shadowed top and left edges.</summary>
    Inset,

    /// <summary>Underline border drawn along the lower edge of the rectangle.</summary>
    Underline
}
