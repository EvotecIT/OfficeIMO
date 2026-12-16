namespace OfficeIMO.Rtf;

/// <summary>
/// Character border formatting for an RTF text run.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed partial class RtfCharacterBorder : IRtfColorElement {
    /// <summary>Border line style.</summary>
    public RtfParagraphBorderStyle Style { get; set; } = RtfParagraphBorderStyle.None;

    /// <summary>Border width value carried by the RTF <c>\brdrw</c> control.</summary>
    public OfficeLength? Width { get; set; }

    private int? _colorIndex;
    private OfficeColor? _color;

    /// <summary>Border colour, or <see langword="null"/> for the automatic colour.</summary>
    public OfficeColor? Color {
        get => RtfColorSlot.Get(ColorOwner, _colorIndex, _color);
        set { _color = value; _colorIndex = null; }
    }

    // The one-based colour table index written to RTF; setting it replaces a colour set through Color.
    internal int? ColorIndex { get => _colorIndex; set { _colorIndex = value; _color = null; } }

    /// <summary>Whether any border formatting is present.</summary>
    public bool HasAnyValue =>
        Style != RtfParagraphBorderStyle.None ||
        Width.HasValue ||
        (ColorIndex.HasValue || _color.HasValue);

    internal void Clear() {
        Style = RtfParagraphBorderStyle.None;
        Width = null;
        ColorIndex = null;
    }

    internal void CopyFrom(RtfCharacterBorder source) {
        Style = source.Style;
        Width = source.Width;
        _colorIndex = source._colorIndex;
        _color = source._color;
        ColorOwner = source.ColorOwner;
    }

    internal RtfDocument? ColorOwner { get; set; }

    void IRtfColorElement.BindColors(RtfDocument document) {
        ColorOwner = document;
        _colorIndex = RtfColorSlot.Bind(document, _colorIndex, _color);
    }
}
