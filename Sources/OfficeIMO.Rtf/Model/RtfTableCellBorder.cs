namespace OfficeIMO.Rtf;

/// <summary>
/// Border formatting for one side of an RTF table cell.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed partial class RtfTableCellBorder {
    /// <summary>Border line style.</summary>
    public RtfTableCellBorderStyle Style { get; set; } = RtfTableCellBorderStyle.None;

    /// <summary>Border width value carried by the RTF <c>\brdrw</c> control.</summary>
    public OfficeLength? Width { get; set; }

    /// <summary>One-based color table index.</summary>
    public int? ColorIndex { get; set; }

    /// <summary>Whether any border formatting is present.</summary>
    public bool HasAnyValue =>
        Style != RtfTableCellBorderStyle.None ||
        Width.HasValue ||
        ColorIndex.HasValue;
}
