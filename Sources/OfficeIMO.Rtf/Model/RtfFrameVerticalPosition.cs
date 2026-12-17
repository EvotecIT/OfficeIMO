namespace OfficeIMO.Rtf;

/// <summary>
/// Vertical placement mode for positioned RTF paragraphs and table rows.
/// </summary>
public enum RtfFrameVerticalPosition {
    /// <summary>Place the frame at an absolute y offset.</summary>
    Absolute,

    /// <summary>Place the frame at a negative-capable y offset.</summary>
    NegativeAbsolute,

    /// <summary>Place the frame at the top of the vertical reference frame.</summary>
    Top,

    /// <summary>Center the frame in the vertical reference frame.</summary>
    Center,

    /// <summary>Place the frame at the bottom of the vertical reference frame.</summary>
    Bottom,

    /// <summary>Place the frame inline.</summary>
    Inline,

    /// <summary>Place the frame inside the vertical reference frame.</summary>
    Inside,

    /// <summary>Place the frame outside the vertical reference frame.</summary>
    Outside
}
