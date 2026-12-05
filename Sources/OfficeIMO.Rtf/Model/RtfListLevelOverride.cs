namespace OfficeIMO.Rtf;

/// <summary>
/// Per-level override metadata inside an RTF list override table entry.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed partial class RtfListLevelOverride {
    /// <summary>Zero-based list level targeted by this override when the source format identifies it explicitly.</summary>
    public int? LevelIndex { get; set; }

    /// <summary>Whether this override replaces formatting for the referenced list level.</summary>
    public bool? OverrideFormat { get; set; }

    /// <summary>Whether this override replaces the starting number for the referenced list level.</summary>
    public bool? OverrideStartAt { get; set; }

    /// <summary>Overridden starting number from <c>\levelstartat</c>, when present.</summary>
    public int? StartAt { get; set; }

    /// <summary>Replacement level formatting when <see cref="OverrideFormat"/> is true.</summary>
    public RtfListLevel? Formatting { get; set; }

    /// <summary>Returns whether this override contains any semantic value.</summary>
    public bool HasAnyValue => OverrideFormat.HasValue || OverrideStartAt.HasValue || StartAt.HasValue || Formatting != null;
}
