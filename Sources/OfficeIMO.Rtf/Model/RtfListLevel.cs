namespace OfficeIMO.Rtf;

/// <summary>
/// Level inside an RTF list definition.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed partial class RtfListLevel {
    /// <summary>Creates a list level.</summary>
    public RtfListLevel(int levelIndex, RtfListKind kind = RtfListKind.Decimal) {
        if (levelIndex < 0) throw new ArgumentOutOfRangeException(nameof(levelIndex), "List level cannot be negative.");
        LevelIndex = levelIndex;
        Kind = kind;
    }

    /// <summary>Zero-based list level index.</summary>
    public int LevelIndex { get; }

    /// <summary>Basic marker kind.</summary>
    public RtfListKind Kind { get; set; }

    /// <summary>RTF numbering format code from <c>\levelnfc</c>, when present.</summary>
    public int? NumberFormat { get; set; }

    /// <summary>RTF numbering format code from <c>\levelnfcn</c>, when present.</summary>
    public int? NumberFormatN { get; set; }

    /// <summary>List marker alignment from <c>\leveljc</c>.</summary>
    public OfficeHorizontalAlignment? Alignment { get; set; }

    /// <summary>Bidirectional-aware list marker alignment from <c>\leveljcn</c>.</summary>
    public OfficeHorizontalAlignment? AlignmentN { get; set; }

    /// <summary>Character that follows the list marker.</summary>
    public RtfListLevelFollowCharacter? FollowCharacter { get; set; }

    /// <summary>Starting number for numbered lists.</summary>
    public int? StartAt { get; set; }

    /// <summary>Legacy minimum distance from the number's right edge to the paragraph text,.</summary>
    public OfficeLength? Space { get; set; }

    /// <summary>Legacy minimum distance from left indent to paragraph text,.</summary>
    public OfficeLength? Indent { get; set; }

    /// <summary>Whether previous-level numbers should be displayed as Arabic numbers.</summary>
    public bool? LegalNumbering { get; set; }

    /// <summary>Whether this level does not restart when a higher level increments.</summary>
    public bool? NoRestart { get; set; }

    /// <summary>Optional picture bullet index from <c>\levelpicture</c>.</summary>
    public int? PictureIndex { get; set; }

    /// <summary>The picture shown as the bullet. Several levels can share one picture, and writing RTF numbers the pictures itself.</summary>
    public RtfImage? Picture { get; set; }

    /// <summary>Whether picture bullets should keep their original size.</summary>
    public bool PictureNoSize { get; set; }

    /// <summary>Marker template from <c>\leveltext</c>, with %1 through %9 denoting the corresponding level number.</summary>
    public string? Text { get; set; }

    /// <summary>One-based placeholder offsets from <c>\levelnumbers</c>. Null lets normalized output derive the offsets from <see cref="Text"/>.</summary>
    public string? Numbers { get; set; }

    /// <summary>Start (left) indentation.</summary>
    public OfficeLength? IndentStart { get; set; }

    /// <summary>First-line indentation.</summary>
    public OfficeLength? FirstLineIndent { get; set; }

    /// <summary>Character formatting of the marker itself, such as the symbol font of a bullet. Unset values follow the paragraph's text.</summary>
    public RtfRun MarkerFormat { get; internal set; } = new RtfRun(string.Empty);
}
