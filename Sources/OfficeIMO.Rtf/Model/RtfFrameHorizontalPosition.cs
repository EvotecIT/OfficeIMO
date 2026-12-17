namespace OfficeIMO.Rtf;

/// <summary>
/// Horizontal placement mode for positioned RTF paragraphs and table rows.
/// </summary>
public enum RtfFrameHorizontalPosition {
    /// <summary>Place the frame at an absolute x offset.</summary>
    Absolute,

    /// <summary>Place the frame at a negative-capable x offset.</summary>
    NegativeAbsolute,

    /// <summary>Place the frame at the left of the horizontal reference frame.</summary>
    Left,

    /// <summary>Center the frame in the horizontal reference frame.</summary>
    Center,

    /// <summary>Place the frame at the right of the horizontal reference frame.</summary>
    Right,

    /// <summary>Place the frame inside the horizontal reference frame.</summary>
    Inside,

    /// <summary>Place the frame outside the horizontal reference frame.</summary>
    Outside
}
