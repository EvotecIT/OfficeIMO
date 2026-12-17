namespace OfficeIMO.Rtf;

/// <summary>
/// Vertical reference frame for positioned RTF paragraphs and table rows.
/// </summary>
public enum RtfFrameVerticalAnchor {
    /// <summary>Use the page margin as the vertical frame.</summary>
    Margin,

    /// <summary>Use the following unframed paragraph as the vertical frame.</summary>
    Paragraph,

    /// <summary>Use the page as the vertical frame.</summary>
    Page
}
