namespace OfficeIMO.Pdf;

/// <summary>
/// Formatting that a <see cref="PdfParagraph"/> copies into each run it creates afterwards.
/// Changing a default never changes runs that already exist; format an existing run through its own setters.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed class PdfTextRunDefaults {
    private OfficeIMO.OfficeTextDecorationStyle _underlineStyle;
    private OfficeIMO.OfficeTextDecorationStyle _strikethroughStyle;
    private global::OfficeIMO.OfficeLength? _fontSize;
    private string? _fontFamily;
    private PdfStandardFont? _standardFont;
    private OfficeTextBaseline _baseline;
    private OfficeIMO.Drawing.OfficeTextFeatureSettings _featureSettings = OfficeIMO.Drawing.OfficeTextFeatureSettings.Default;
    private double _horizontalTextScaling = 100D;

    internal PdfTextRunDefaults(global::OfficeIMO.OfficeColor? color) { Color = color; }

    /// <summary>Whether new runs are bold.</summary>
    public bool Bold { get; set; }

    /// <summary>Whether new runs are italic.</summary>
    public bool Italic { get; set; }

    /// <summary>Underline pattern for new runs. <see cref="OfficeIMO.OfficeTextDecorationStyle.None"/> leaves them without underline.</summary>
    public OfficeIMO.OfficeTextDecorationStyle UnderlineStyle {
        get => _underlineStyle;
        set { PdfTextRun.ValidateUnderlineStyle(value, nameof(UnderlineStyle)); _underlineStyle = value; }
    }

    /// <summary>Strikethrough pattern for new runs. <see cref="OfficeIMO.OfficeTextDecorationStyle.None"/> leaves them without strikethrough.</summary>
    public OfficeIMO.OfficeTextDecorationStyle StrikethroughStyle {
        get => _strikethroughStyle;
        set { PdfTextRun.ValidateStrikethroughStyle(value, nameof(StrikethroughStyle)); _strikethroughStyle = value; }
    }

    /// <summary>Foreground colour for new runs. Starts with the colour passed when the paragraph was added.</summary>
    public global::OfficeIMO.OfficeColor? Color { get; set; }

    /// <summary>Background colour for new runs, useful for highlights.</summary>
    public global::OfficeIMO.OfficeColor? BackgroundColor { get; set; }

    /// <summary>Font size for new runs. Null uses the paragraph font size.</summary>
    public global::OfficeIMO.OfficeLength? FontSize {
        get => _fontSize;
        set { if (value.HasValue) Guard.Positive(value.Value.ToPoints(), nameof(FontSize)); _fontSize = value; }
    }

    /// <summary>Registered embedded font family for new runs. Null uses the paragraph or document font.</summary>
    public string? FontFamily {
        get => _fontFamily;
        set { if (value != null) Guard.NotNullOrWhiteSpace(value, nameof(FontFamily)); _fontFamily = value?.Trim(); }
    }

    /// <summary>Standard PDF font for new runs. Null uses the paragraph or document font.</summary>
    public PdfStandardFont? StandardFont {
        get => _standardFont;
        set {
            if (value.HasValue) Guard.StandardFont(value.Value, nameof(StandardFont), "Text run font must be one of the supported standard PDF fonts.");
            _standardFont = value;
        }
    }

    /// <summary>Baseline placement for new runs.</summary>
    public OfficeTextBaseline Baseline {
        get => _baseline;
        set { Guard.TextBaseline(value, nameof(Baseline)); _baseline = value; }
    }

    /// <summary>OpenType feature selections for new text runs, including kerning.</summary>
    public OfficeIMO.Drawing.OfficeTextFeatureSettings FeatureSettings {
        get => _featureSettings;
        set { Guard.NotNull(value, nameof(FeatureSettings)); _featureSettings = value; }
    }

    /// <summary>Horizontal glyph width percentage for new text runs. 100 is normal width.</summary>
    public double HorizontalTextScaling {
        get => _horizontalTextScaling;
        set { Guard.Positive(value, nameof(HorizontalTextScaling)); _horizontalTextScaling = value; }
    }

    /// <summary>Additional advance after each glyph of new text runs. Zero is normal spacing.</summary>
    public global::OfficeIMO.OfficeLength CharacterSpacing { get; set; }

    /// <summary>Raises (positive) or lowers new text runs from the baseline, in points, without changing the line box.</summary>
    internal double BaselineShift { get; set; }

    /// <summary>Automatic hyphenation of new text runs, or null to keep their words whole.</summary>
    internal PdfTextHyphenation? Hyphenation { get; set; }

    /// <summary>Where the words of new text runs may end a line, or null for the default rules.</summary>
    internal PdfTextLineBreakRules? LineBreakRules { get; set; }

    /// <summary>The stated direction of new text runs, or null to read it from their characters.</summary>
    internal PdfTextEmbedding? Embedding { get; set; }

    /// <summary>How far an effect of new text runs, such as a shadow, makes their line box reach up and down.</summary>
    internal (double Above, double Below) EffectReach { get; set; }

    /// <summary>Whether the font of new text runs adds no East Asian leading to their line box.</summary>
    internal bool OmitsEastAsianLeading { get; set; }

    /// <summary>The size the line box of new text runs is measured at, or 0 for their own size.</summary>
    internal double LineBoxFontSize { get; set; }

    /// <summary>The effects drawn with new text runs, or null for none.</summary>
    internal PdfRunEffects? Effects { get; set; }
}
