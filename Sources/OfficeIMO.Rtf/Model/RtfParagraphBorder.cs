namespace OfficeIMO.Rtf;

/// <summary>
/// Border formatting for one side of an RTF paragraph.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed partial class RtfParagraphBorder : IRtfColorElement {
    /// <summary>Border line style.</summary>
    public RtfParagraphBorderStyle Style { get => DirectStyle ?? RtfParagraphBorderStyle.None; set => DirectStyle = value; }

    /// <summary>Authored border style. An explicit None clears an inherited border; null inherits.</summary>
    public RtfParagraphBorderStyle? DirectStyle { get; set; }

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
        DirectStyle.HasValue ||
        Width.HasValue ||
        (ColorIndex.HasValue || _color.HasValue);

    internal RtfDocument? ColorOwner { get; set; }

    void IRtfColorElement.BindColors(RtfDocument document) {
        ColorOwner = document;
        _colorIndex = RtfColorSlot.Bind(document, _colorIndex, _color);
    }
}
