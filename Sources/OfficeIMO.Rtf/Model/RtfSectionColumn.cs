namespace OfficeIMO.Rtf;

/// <summary>
/// Section column definition used when an RTF section has unequal column widths or gaps.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed partial class RtfSectionColumn {
    /// <summary>Creates an empty section column definition.</summary>
    public RtfSectionColumn() {
    }

    /// <summary>Creates a section column definition with optional width and spacing.</summary>
    public RtfSectionColumn(OfficeLength? width = null, OfficeLength? spaceAfter = null) {
        Width = width;
        SpaceAfter = spaceAfter;
    }

    /// <summary>Column width, represented by <c>\colw</c>.</summary>
    public OfficeLength? Width { get; set; }

    /// <summary>Space after the column, represented by <c>\colsr</c>.</summary>
    public OfficeLength? SpaceAfter { get; set; }

    internal bool HasAnyValue => WidthTwips.HasValue || SpaceAfterTwips.HasValue;
}
