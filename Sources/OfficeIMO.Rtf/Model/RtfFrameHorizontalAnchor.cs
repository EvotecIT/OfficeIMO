namespace OfficeIMO.Rtf;

/// <summary>
/// Horizontal reference frame for positioned RTF paragraphs and table rows.
/// </summary>
public enum RtfFrameHorizontalAnchor {
    /// <summary>Use the containing column as the horizontal frame.</summary>
    Column,

    /// <summary>Use the page margin as the horizontal frame.</summary>
    Margin,

    /// <summary>Use the page as the horizontal frame.</summary>
    Page
}
