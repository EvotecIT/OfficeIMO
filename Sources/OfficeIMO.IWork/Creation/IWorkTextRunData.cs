namespace OfficeIMO.IWork;

/// <summary>An immutable character run for template-free native iWork creation.</summary>
public sealed class IWorkTextRunData {
    /// <summary>Creates a run with one font, size, opaque sRGB color and character decoration.</summary>
    /// <remarks>CR and CRLF normalize to LF. Native font availability and wrapping depend on the application. An unset font size is 32 points.</remarks>
    public IWorkTextRunData(string text, string fontFamily = "Arial", OfficeLength? fontSize = null,
        OfficeColor? color = null, bool bold = false, bool italic = false, bool underline = false, bool strikethrough = false)
        : this(text, fontFamily, IWorkUnits.ToPoints(fontSize, 32f), IWorkCreationValidation.ValidateColor(color, OfficeColor.Black, nameof(color)), bold, italic, underline, strikethrough) { }

    internal IWorkTextRunData(string text, string fontFamily, float fontSizePoints, OfficeColor color,
        bool bold = false, bool italic = false, bool underline = false, bool strikethrough = false, bool allowTabs = false) {
        Text = IWorkCreationValidation.NormalizeText(text, allowTabs);
        IWorkCreationValidation.ValidateFontName(fontFamily);
        IWorkCreationValidation.ValidatePositive(fontSizePoints, nameof(fontSizePoints));
        FontFamily = fontFamily; FontSizePoints = fontSizePoints; Color = color;
        Bold = bold; Italic = italic; Underline = underline; Strikethrough = strikethrough;
    }

    /// <summary>Gets text with normalized LF line breaks.</summary>
    public string Text { get; }
    /// <summary>Gets the requested native font name.</summary>
    public string FontFamily { get; }
    internal float FontSizePoints { get; }
    /// <summary>Gets the font size.</summary>
    public OfficeLength FontSize => IWorkUnits.FromPoints(FontSizePoints);
    /// <summary>Gets the opaque sRGB foreground color.</summary>
    public OfficeColor Color { get; }
    /// <summary>Gets whether the run is bold.</summary>
    public bool Bold { get; }
    /// <summary>Gets whether the run is italic.</summary>
    public bool Italic { get; }
    /// <summary>Gets whether the run has a single underline.</summary>
    public bool Underline { get; }
    /// <summary>Gets whether the run has a single strikethrough.</summary>
    public bool Strikethrough { get; }

    internal bool HasDecoration => Bold || Italic || Underline || Strikethrough;
}
