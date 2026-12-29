namespace OfficeIMO.Pdf;

/// <summary>
/// Inline text segment with basic styling.
/// </summary>
public sealed partial class PdfTextRun {
    /// <summary>Text content of this run.</summary>
    public string Text => _rare?.PageNumber?.Text ?? _text;
    private readonly string _text;
    /// <summary>True when bold style is applied.</summary>
    public bool Bold { get; private set; }
    /// <summary>True when underline is applied.</summary>
    public bool Underline => UnderlineStyle != OfficeIMO.OfficeTextDecorationStyle.None;
    /// <summary>Underline pattern rendered by the PDF writer.</summary>
    public OfficeIMO.OfficeTextDecorationStyle UnderlineStyle { get => (OfficeIMO.OfficeTextDecorationStyle)_underline; private set => _underline = (byte)value; }
    /// <summary>True when strikethrough is applied.</summary>
    public bool Strikethrough => StrikethroughStyle != OfficeIMO.OfficeTextDecorationStyle.None;
    /// <summary>Strikethrough pattern rendered by the PDF writer.</summary>
    public OfficeIMO.OfficeTextDecorationStyle StrikethroughStyle { get => (OfficeIMO.OfficeTextDecorationStyle)_strikethrough; private set => _strikethrough = (byte)value; }
    /// <summary>Optional underline and strikethrough color. Null uses the run foreground color.</summary>
    public global::OfficeIMO.OfficeColor? DecorationColor => _colors?.Decoration;
    /// <summary>True when italic style is applied.</summary>
    public bool Italic { get; private set; }
    /// <summary>Run foreground color (if any).</summary>
    public global::OfficeIMO.OfficeColor? Color {
        get => _colors?.Foreground;
        private set => _colors = RunColors.Create(value, BackgroundColor, DecorationColor);
    }
    /// <summary>Optional run background color, useful for highlights.</summary>
    public global::OfficeIMO.OfficeColor? BackgroundColor {
        get => _colors?.Background;
        private set => _colors = RunColors.Create(Color, value, DecorationColor);
    }

    // Most runs carry no color, and a nullable color is large, so the three colors live in one holder that exists
    // only when a run has at least one of them.
    private RunColors? _colors;

    private sealed class RunColors {
        private RunColors(global::OfficeIMO.OfficeColor? foreground, global::OfficeIMO.OfficeColor? background, global::OfficeIMO.OfficeColor? decoration) {
            Foreground = foreground; Background = background; Decoration = decoration;
        }
        internal global::OfficeIMO.OfficeColor? Foreground { get; }
        internal global::OfficeIMO.OfficeColor? Background { get; }
        internal global::OfficeIMO.OfficeColor? Decoration { get; }

        // Runs written in a row usually share their colors (a converted sheet colors every cell), and a holder never
        // changes, so the last one made on this thread is reused when the colors are equal.
        [ThreadStatic] private static RunColors? _last;

        internal static RunColors? Create(global::OfficeIMO.OfficeColor? foreground, global::OfficeIMO.OfficeColor? background, global::OfficeIMO.OfficeColor? decoration) {
            if (!foreground.HasValue && !background.HasValue && !decoration.HasValue) return null;
            RunColors? last = _last;
            if (last != null && Nullable.Equals(last.Foreground, foreground) && Nullable.Equals(last.Background, background)
                && Nullable.Equals(last.Decoration, decoration)) return last;
            return _last = new RunColors(foreground, background, decoration);
        }
    }
    /// <summary>Optional font size for this run. When null, the paragraph font size is used.</summary>
    public global::OfficeIMO.OfficeLength? FontSize { get; private set; }
    /// <summary>Optional standard PDF font for this run. When null, the paragraph/document font is used.</summary>
    public PdfStandardFont? StandardFont {
        get => _standardFont == 0 ? null : (PdfStandardFont)(_standardFont - 1);
        private set => _standardFont = value.HasValue ? (byte)((int)value.GetValueOrDefault() + 1) : (byte)0;
    }
    /// <summary>Optional registered embedded font family for this run. This does not consume a standard-font compatibility slot; <see cref="StandardFont"/> remains the fallback when the family is unavailable.</summary>
    public string? FontFamily { get; private set; }
    /// <summary>Optional hyperlink URI associated with this run.</summary>
    public string? LinkUri {
        get => _rare?.LinkUri;
        private set { if (_rare != null || value != null) EditRare().LinkUri = value; }
    }
    /// <summary>Optional named destination associated with this run.</summary>
    public string? LinkDestinationName {
        get => _rare?.LinkDestinationName;
        private set { if (_rare != null || value != null) EditRare().LinkDestinationName = value; }
    }
    /// <summary>Optional hyperlink annotation contents, used by readers as link metadata.</summary>
    public string? LinkContents {
        get => _rare?.LinkContents;
        private set { if (_rare != null || value != null) EditRare().LinkContents = value; }
    }
    /// <summary>Baseline placement for this run.</summary>
    public OfficeTextBaseline Baseline { get => (OfficeTextBaseline)_baseline; private set => _baseline = (byte)value; }
    /// <summary>Leader fill used when this run represents a paragraph tab.</summary>
    public PdfTabLeaderStyle TabLeader => (PdfTabLeaderStyle)_tabLeader;
    /// <summary>Alignment used when this run represents a paragraph tab.</summary>
    public PdfTabAlignment TabAlignment => (PdfTabAlignment)_tabAlignment;
    /// <summary>Optional inline visual carried by this run instead of text.</summary>
    public PdfInlineElement? InlineElement {
        get => _rare?.InlineElement;
        private set { if (_rare != null || value != null) EditRare().InlineElement = value; }
    }
    /// <summary>Optional OpenType feature selections for this run.</summary>
    public OfficeIMO.Drawing.OfficeTextFeatureSettings FeatureSettings { get; private set; }
    internal double HorizontalOffset {
        get => _rare?.HorizontalOffset ?? 0D;
        private set { if (_rare != null || value != 0D) EditRare().HorizontalOffset = value; }
    }

    // Links, inline objects, fields, anchors and spacing are rare, so a run carries them in one holder made only when
    // one is set. Runs are copied with MemberwiseClone, so a run copies the holder before it changes it.
    private RareMembers? _rare;

    private RareMembers EditRare() => _rare = _rare?.Copy() ?? new RareMembers();

    private sealed class RareMembers {
        internal string? LinkUri;
        internal string? LinkDestinationName;
        internal string? LinkContents;
        internal string? LayoutAnchor;
        internal string? SourceText;
        internal PdfInlineElement? InlineElement;
        internal PdfPageNumberText? PageNumber;
        internal double EndSpacing;
        internal PdfInlineFormField? FormField;
        internal PdfEmbeddedFontFallbackCandidate? PlannedFontFallback;
        internal PdfFootnoteDefinition? FootnoteReference;
        internal (double Fraction, double Offset)? RelativeTabStop;
        internal double HorizontalTextScaling = 100D;
        internal double BaselineShift;
        internal PdfTextHyphenation? Hyphenation;
        internal PdfTextLineBreakRules? LineBreakRules;
        internal PdfTextEmbedding? Embedding;
        internal bool IsLabel;
        internal PdfRunEffects? Effects;
        internal PdfFloatClearance FloatClearance;
        internal double HorizontalOffset;
        internal global::OfficeIMO.OfficeLength CharacterSpacing;
        internal PdfScriptLineBox ScriptLineBox;

        internal RareMembers Copy() => (RareMembers)MemberwiseClone();
    }
    internal OfficeIMO.Drawing.OfficeTextDirection TextDirection {
        get => (OfficeIMO.Drawing.OfficeTextDirection)_textDirection;
        private set => _textDirection = (byte)value;
    }

    // A document can hold a run for every cell of a large table, so the style choices take one byte each.
    // The standard font is stored one higher, which leaves zero for none.
    private byte _underline;
    private byte _strikethrough;
    private byte _standardFont;
    private byte _baseline;
    private readonly byte _tabLeader;
    private readonly byte _tabAlignment;
    private byte _textDirection;

    /// <summary>Create a new run with the specified styles and tab alignment.</summary>
    public PdfTextRun(string text, bool bold = false, bool underline = false, global::OfficeIMO.OfficeColor? color = null, bool italic = false, bool strikethrough = false, global::OfficeIMO.OfficeLength? fontSize = null, PdfStandardFont? standardFont = null, string? linkUri = null, string? linkContents = null, OfficeTextBaseline baseline = OfficeTextBaseline.Normal, string? linkDestinationName = null, PdfTabLeaderStyle tabLeader = PdfTabLeaderStyle.None, PdfTabAlignment tabAlignment = PdfTabAlignment.Left, global::OfficeIMO.OfficeColor? backgroundColor = null, string? fontFamily = null, OfficeIMO.OfficeTextDecorationStyle underlineStyle = OfficeIMO.OfficeTextDecorationStyle.None, OfficeIMO.OfficeTextDecorationStyle strikethroughStyle = OfficeIMO.OfficeTextDecorationStyle.None, global::OfficeIMO.OfficeColor? decorationColor = null) {
        Guard.NotNull(text, nameof(text));
        Guard.TextBaseline(baseline, nameof(baseline));
        Guard.TabLeaderStyle(tabLeader, nameof(tabLeader));
        Guard.TabAlignment(tabAlignment, nameof(tabAlignment));
        ValidateUnderlineStyle(underlineStyle, nameof(underlineStyle));
        ValidateStrikethroughStyle(strikethroughStyle, nameof(strikethroughStyle));
        if (fontSize.HasValue) {
            Guard.Positive(fontSize.Value.ToPoints(), nameof(fontSize));
        }
        if (standardFont.HasValue) {
            Guard.StandardFont(standardFont.Value, nameof(standardFont), "Text run font must be one of the supported standard PDF fonts.");
        }
        if (fontFamily != null) {
            Guard.NotNullOrWhiteSpace(fontFamily, nameof(fontFamily));
        }
        if (linkUri != null && linkDestinationName != null) {
            throw new System.ArgumentException("A text run link can target either a URI or a bookmark, not both.", nameof(linkDestinationName));
        }

        if ((tabLeader != PdfTabLeaderStyle.None || tabAlignment != PdfTabAlignment.Left) && text != "\t") {
            throw new System.ArgumentException("Tab leaders and alignment can only be applied to explicit tab runs.", nameof(tabAlignment));
        }

        bool hasLinkTarget = linkUri != null || linkDestinationName != null;
        if (linkContents != null && !hasLinkTarget) {
            throw new System.ArgumentException("Link annotation contents require a link target.", nameof(linkContents));
        }

        if (linkUri != null) {
            Guard.NotNullOrWhiteSpace(text, nameof(text));
            Guard.UriAction(linkUri, nameof(linkUri));
        }

        if (linkDestinationName != null) {
            Guard.NotNullOrWhiteSpace(text, nameof(text));
            Guard.NotNullOrWhiteSpace(linkDestinationName, nameof(linkDestinationName));
        }

        if (hasLinkTarget && linkContents != null) {
            Guard.NotNullOrWhiteSpace(linkContents, nameof(linkContents));
        }

        _text = text;
        Bold = bold;
        UnderlineStyle = underlineStyle != OfficeIMO.OfficeTextDecorationStyle.None
            ? underlineStyle
            : underline ? OfficeIMO.OfficeTextDecorationStyle.Single : OfficeIMO.OfficeTextDecorationStyle.None;
        Italic = italic;
        StrikethroughStyle = strikethroughStyle != OfficeIMO.OfficeTextDecorationStyle.None
            ? strikethroughStyle
            : strikethrough ? OfficeIMO.OfficeTextDecorationStyle.Single : OfficeIMO.OfficeTextDecorationStyle.None;
        _colors = RunColors.Create(color, backgroundColor, decorationColor);
        FontSize = fontSize;
        StandardFont = standardFont;
        FontFamily = fontFamily?.Trim();
        LinkUri = linkUri;
        LinkDestinationName = linkDestinationName;
        LinkContents = hasLinkTarget ? linkContents ?? text : null;
        Baseline = baseline;
        _tabLeader = (byte)tabLeader;
        _tabAlignment = (byte)tabAlignment;
        InlineElement = null;
        FeatureSettings = OfficeIMO.Drawing.OfficeTextFeatureSettings.Default;
        TextDirection = OfficeIMO.Drawing.OfficeTextDirection.Auto;
    }

    private PdfTextRun(PdfInlineElement inlineElement)
        : this(inlineElement, (inlineElement as PdfInlineFormWidget)?.SourceRun) { }

    private PdfTextRun(PdfInlineElement inlineElement, PdfTextRun? metricStyle)
        : this(string.Empty, bold: metricStyle?.Bold ?? false, underline: metricStyle?.Underline ?? false,
            color: metricStyle?.Color, italic: metricStyle?.Italic ?? false, strikethrough: metricStyle?.Strikethrough ?? false,
            fontSize: metricStyle?.FontSize, standardFont: metricStyle?.StandardFont,
            baseline: metricStyle?.Baseline ?? OfficeTextBaseline.Normal,
            backgroundColor: metricStyle?.BackgroundColor, fontFamily: metricStyle?.FontFamily,
            underlineStyle: metricStyle?.UnderlineStyle ?? OfficeIMO.OfficeTextDecorationStyle.None,
            strikethroughStyle: metricStyle?.StrikethroughStyle ?? OfficeIMO.OfficeTextDecorationStyle.None,
            decorationColor: metricStyle?.DecorationColor) {
        metricStyle?.CopyRunFormattingTo(this);
        InlineElement = inlineElement ?? throw new ArgumentNullException(nameof(inlineElement));
        FormField = (inlineElement as PdfInlineFormWidget)?.Field;
    }

    /// <summary>Creates a run with the paragraph's default formatting. Chain <c>Bold()</c>, <c>Italic()</c>, <c>Underline()</c> and the other run methods to style it.</summary>
    public static PdfTextRun Create(string text, global::OfficeIMO.OfficeColor? color = null, global::OfficeIMO.OfficeLength? fontSize = null, global::OfficeIMO.OfficeColor? backgroundColor = null, PdfStandardFont? standardFont = null, string? fontFamily = null) => new PdfTextRun(text, bold: false, underline: false, color: color, italic: false, strikethrough: false, fontSize: fontSize, standardFont: standardFont, backgroundColor: backgroundColor, fontFamily: fontFamily);
    /// <summary>Create an explicit line-break run.</summary>
    public static PdfTextRun LineBreak() => new PdfTextRun("\n", bold: false, underline: false, color: null, italic: false, strikethrough: false);
    /// <summary>Create an explicit paragraph tab run with alignment.</summary>
    public static PdfTextRun Tab(PdfTabLeaderStyle leader = PdfTabLeaderStyle.None, PdfTabAlignment alignment = PdfTabAlignment.Left) => new PdfTextRun("\t", tabLeader: leader, tabAlignment: alignment);
    /// <summary>Create an inline visual run.</summary>
    public static PdfTextRun Inline(PdfInlineElement element) => new PdfTextRun(element);
    /// <summary>Create a superscript run.</summary>
    public static PdfTextRun Superscript(string text, global::OfficeIMO.OfficeColor? color = null, global::OfficeIMO.OfficeLength? fontSize = null, global::OfficeIMO.OfficeColor? backgroundColor = null, PdfStandardFont? standardFont = null, string? fontFamily = null) => new PdfTextRun(text, bold: false, underline: false, color: color, italic: false, strikethrough: false, fontSize: fontSize, standardFont: standardFont, baseline: OfficeTextBaseline.Superscript, backgroundColor: backgroundColor, fontFamily: fontFamily);
    /// <summary>Create a subscript run.</summary>
    public static PdfTextRun Subscript(string text, global::OfficeIMO.OfficeColor? color = null, global::OfficeIMO.OfficeLength? fontSize = null, global::OfficeIMO.OfficeColor? backgroundColor = null, PdfStandardFont? standardFont = null, string? fontFamily = null) => new PdfTextRun(text, bold: false, underline: false, color: color, italic: false, strikethrough: false, fontSize: fontSize, standardFont: standardFont, baseline: OfficeTextBaseline.Subscript, backgroundColor: backgroundColor, fontFamily: fontFamily);
    /// <summary>Create a copy with transformed text casing while preserving all run formatting and link metadata.</summary>
    public PdfTextRun WithTextCase(OfficeIMO.Drawing.OfficeTextCase textCase, System.Globalization.CultureInfo? culture = null) {
        if (InlineElement != null) return this;
        string transformed = OfficeIMO.Drawing.OfficeTextCaseTransformer.Apply(Text, textCase, culture);
        return CopyRunFormattingTo(new PdfTextRun(transformed, Bold, Underline, Color, Italic, Strikethrough, FontSize, StandardFont, LinkUri, LinkContents, Baseline, LinkDestinationName, TabLeader, TabAlignment, BackgroundColor, FontFamily, UnderlineStyle, StrikethroughStyle, DecorationColor));
    }

    internal PdfTextRun WithFeatureSettings(OfficeIMO.Drawing.OfficeTextFeatureSettings featureSettings) {
#if NET6_0_OR_GREATER
        System.ArgumentNullException.ThrowIfNull(featureSettings);
#else
        System.ArgumentNullException.ThrowIfNull(featureSettings);
#endif
        if (InlineElement != null) return this;
        var copy = CopyRunFormattingTo(new PdfTextRun(Text, Bold, Underline, Color, Italic, Strikethrough, FontSize, StandardFont, LinkUri, LinkContents, Baseline, LinkDestinationName, TabLeader, TabAlignment, BackgroundColor, FontFamily, UnderlineStyle, StrikethroughStyle, DecorationColor));
        copy.FeatureSettings = featureSettings;
        copy.HorizontalOffset = HorizontalOffset;
        copy.TextDirection = TextDirection;
        return copy;
    }

    /// <summary>Returns a copy of this run with different text and the same formatting.</summary>
    /// <remarks>Link targets are kept only when the new text is not blank. Inline elements are returned unchanged.</remarks>
    public PdfTextRun WithText(string text) {
        Guard.NotNull(text, nameof(text));
        if (InlineElement != null || string.Equals(text, Text, StringComparison.Ordinal)) return this;
        // A link needs visible text; a value that resolves to nothing keeps the formatting without the link.
        bool keepLink = !string.IsNullOrWhiteSpace(text);
        var copy = CopyRunFormattingTo(new PdfTextRun(text, Bold, Underline, Color, Italic, Strikethrough, FontSize, StandardFont,
            keepLink ? LinkUri : null, keepLink ? LinkContents : null, Baseline, keepLink ? LinkDestinationName : null,
            TabLeader, TabAlignment, BackgroundColor, FontFamily, UnderlineStyle, StrikethroughStyle, DecorationColor));
        copy.FeatureSettings = FeatureSettings;
        copy.HorizontalOffset = HorizontalOffset;
        copy.TextDirection = TextDirection;
        copy.SourceText = null;
        return copy;
    }

    internal PdfTextRun WithHorizontalOffset(double horizontalOffset) {
        if (horizontalOffset < 0D || double.IsNaN(horizontalOffset) || double.IsInfinity(horizontalOffset)) {
            throw new ArgumentOutOfRangeException(nameof(horizontalOffset), "Horizontal text offsets must be finite and non-negative.");
        }
        if (InlineElement != null) return this;
        var copy = CopyRunFormattingTo(new PdfTextRun(Text, Bold, Underline, Color, Italic, Strikethrough, FontSize, StandardFont, LinkUri, LinkContents, Baseline, LinkDestinationName, TabLeader, TabAlignment, BackgroundColor, FontFamily, UnderlineStyle, StrikethroughStyle, DecorationColor));
        copy.FeatureSettings = FeatureSettings;
        copy.HorizontalOffset = horizontalOffset;
        copy.TextDirection = TextDirection;
        return copy;
    }

    internal PdfTextRun WithTextDirection(OfficeIMO.Drawing.OfficeTextDirection textDirection) {
        if (textDirection is not OfficeIMO.Drawing.OfficeTextDirection.Auto and
            not OfficeIMO.Drawing.OfficeTextDirection.LeftToRight and
            not OfficeIMO.Drawing.OfficeTextDirection.RightToLeft and
            not OfficeIMO.Drawing.OfficeTextDirection.TopToBottom) {
            throw new ArgumentOutOfRangeException(nameof(textDirection));
        }
        if (InlineElement != null) return this;
        var copy = CopyRunFormattingTo(new PdfTextRun(Text, Bold, Underline, Color, Italic, Strikethrough, FontSize, StandardFont, LinkUri, LinkContents, Baseline, LinkDestinationName, TabLeader, TabAlignment, BackgroundColor, FontFamily, UnderlineStyle, StrikethroughStyle, DecorationColor));
        copy.FeatureSettings = FeatureSettings;
        copy.HorizontalOffset = HorizontalOffset;
        copy.TextDirection = textDirection;
        return copy;
    }
    /// <summary>Create a hyperlink run with native decoration styles.</summary>
    /// <param name="text">Link text.</param>
    /// <param name="uri">Absolute URI or catalog-base-relative URI.</param>
    /// <param name="color">Optional link color.</param>
    /// <param name="underline">Whether to underline the link text.</param>
    /// <param name="contents">Optional link annotation contents.</param>
    /// <param name="baseline">Baseline placement for this run.</param>
    /// <param name="fontSize">Optional physical run font size.</param>
    /// <param name="backgroundColor">Optional run background color.</param>
    /// <param name="standardFont">Optional standard font for this run.</param>
    /// <param name="fontFamily">Optional registered embedded family name. <paramref name="standardFont"/> remains its fallback.</param>
    /// <param name="underlineStyle">Optional underline pattern.</param>
    /// <param name="strikethroughStyle">Optional strikethrough pattern.</param>
    public static PdfTextRun Link(string text, string uri, global::OfficeIMO.OfficeColor? color = null, bool underline = true, string? contents = null, OfficeTextBaseline baseline = OfficeTextBaseline.Normal, global::OfficeIMO.OfficeLength? fontSize = null, global::OfficeIMO.OfficeColor? backgroundColor = null, PdfStandardFont? standardFont = null, string? fontFamily = null, OfficeIMO.OfficeTextDecorationStyle underlineStyle = OfficeIMO.OfficeTextDecorationStyle.None, OfficeIMO.OfficeTextDecorationStyle strikethroughStyle = OfficeIMO.OfficeTextDecorationStyle.None) {
        Guard.UriAction(uri, nameof(uri));
        return new PdfTextRun(text, bold: false, underline: underline, color: color, italic: false, strikethrough: false, fontSize: fontSize, standardFont: standardFont, linkUri: uri, linkContents: contents, baseline: baseline, backgroundColor: backgroundColor, fontFamily: fontFamily, underlineStyle: underlineStyle, strikethroughStyle: strikethroughStyle);
    }
    /// <summary>Create a hyperlink run that points to a document bookmark with native decoration styles.</summary>
    /// <param name="text">Link text.</param>
    /// <param name="bookmarkName">Named destination created with <see cref="PdfDocument.Bookmark(string)"/>.</param>
    /// <param name="color">Optional link color.</param>
    /// <param name="underline">Whether to underline the link text.</param>
    /// <param name="contents">Optional link annotation contents.</param>
    /// <param name="baseline">Baseline placement for this run.</param>
    /// <param name="fontSize">Optional physical run font size.</param>
    /// <param name="backgroundColor">Optional run background color.</param>
    /// <param name="standardFont">Optional standard font for this run.</param>
    /// <param name="fontFamily">Optional registered embedded family name. <paramref name="standardFont"/> remains its fallback.</param>
    /// <param name="underlineStyle">Optional underline pattern.</param>
    /// <param name="strikethroughStyle">Optional strikethrough pattern.</param>
    public static PdfTextRun LinkToBookmark(string text, string bookmarkName, global::OfficeIMO.OfficeColor? color = null, bool underline = true, string? contents = null, OfficeTextBaseline baseline = OfficeTextBaseline.Normal, global::OfficeIMO.OfficeLength? fontSize = null, global::OfficeIMO.OfficeColor? backgroundColor = null, PdfStandardFont? standardFont = null, string? fontFamily = null, OfficeIMO.OfficeTextDecorationStyle underlineStyle = OfficeIMO.OfficeTextDecorationStyle.None, OfficeIMO.OfficeTextDecorationStyle strikethroughStyle = OfficeIMO.OfficeTextDecorationStyle.None) {
        Guard.NotNullOrWhiteSpace(bookmarkName, nameof(bookmarkName));
        return new PdfTextRun(text, bold: false, underline: underline, color: color, italic: false, strikethrough: false, fontSize: fontSize, standardFont: standardFont, linkContents: contents, baseline: baseline, linkDestinationName: bookmarkName, backgroundColor: backgroundColor, fontFamily: fontFamily, underlineStyle: underlineStyle, strikethroughStyle: strikethroughStyle);
    }
}
