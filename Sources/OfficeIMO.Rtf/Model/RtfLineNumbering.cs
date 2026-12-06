namespace OfficeIMO.Rtf;

/// <summary>
/// Section line-numbering settings.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed partial class RtfLineNumbering {
    /// <summary>Line-number increment modulus. A value of 0 represents no line numbering.</summary>
    public int? CountBy { get; set; }

    /// <summary>Distance from line numbers to the left text margin in twips.</summary>
    public int? DistanceFromTextTwips { get; set; }

    /// <summary>Beginning line number.</summary>
    public int? StartNumber { get; set; }

    /// <summary>Line-number restart behavior.</summary>
    public RtfLineNumberRestart? Restart { get; set; }

    /// <summary>Whether any line-numbering control has been set.</summary>
    public bool HasAnyValue =>
        CountBy.HasValue ||
        DistanceFromTextTwips.HasValue ||
        StartNumber.HasValue ||
        Restart.HasValue;

    internal void Clear() {
        CountBy = null;
        DistanceFromTextTwips = null;
        StartNumber = null;
        Restart = null;
    }
}
