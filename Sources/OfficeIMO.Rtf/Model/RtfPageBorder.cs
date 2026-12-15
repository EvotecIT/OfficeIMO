namespace OfficeIMO.Rtf;

/// <summary>
/// Formatting for one side of an RTF page border.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed partial class RtfPageBorder : IRtfColorElement {
    /// <summary>Border line style.</summary>
    public RtfPageBorderStyle Style { get; set; } = RtfPageBorderStyle.None;

    /// <summary>Border width value carried by the RTF <c>\brdrw</c> control.</summary>
    public OfficeLength? Width { get; set; }

    /// <summary>Space between the page border and the measured edge, represented by <c>\brsp</c> in whole points.</summary>
    public OfficeLength? Space { get; set; }

    private int? _colorIndex;
    private OfficeColor? _color;

    /// <summary>Border colour, or <see langword="null"/> for the automatic colour.</summary>
    public OfficeColor? Color {
        get => RtfColorSlot.Get(ColorOwner, _colorIndex, _color);
        set { _color = value; _colorIndex = null; }
    }

    // The one-based colour table index written to RTF; setting it replaces a colour set through Color.
    internal int? ColorIndex { get => _colorIndex; set { _colorIndex = value; _color = null; } }

    /// <summary>Whether the border has a shadow effect.</summary>
    public bool Shadow { get; set; }

    /// <summary>Whether the border is displayed as a frame border.</summary>
    public bool Frame { get; set; }

    /// <summary>Whether any border formatting is present.</summary>
    public bool HasAnyValue =>
        Style != RtfPageBorderStyle.None ||
        Width.HasValue ||
        Space.HasValue ||
        (ColorIndex.HasValue || _color.HasValue) ||
        Shadow ||
        Frame;

    internal void Clear() {
        Style = RtfPageBorderStyle.None;
        Width = null;
        Space = null;
        ColorIndex = null;
        Shadow = false;
        Frame = false;
    }

    internal RtfDocument? ColorOwner { get; set; }

    void IRtfColorElement.BindColors(RtfDocument document) {
        ColorOwner = document;
        _colorIndex = RtfColorSlot.Bind(document, _colorIndex, _color);
    }
}
