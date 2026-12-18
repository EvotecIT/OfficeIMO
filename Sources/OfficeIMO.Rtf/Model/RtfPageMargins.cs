namespace OfficeIMO.Rtf;

/// <summary>
/// Page margins of an RTF document or section. A null margin is not authored and inherits the document value.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed partial class RtfPageMargins {
    /// <summary>Top margin.</summary>
    public OfficeLength? Top { get; set; }

    /// <summary>Bottom margin.</summary>
    public OfficeLength? Bottom { get; set; }

    /// <summary>Left margin.</summary>
    public OfficeLength? Left { get; set; }

    /// <summary>Right margin.</summary>
    public OfficeLength? Right { get; set; }
}
