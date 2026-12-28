namespace OfficeIMO.Pdf;

public sealed partial class PdfTextRun {
    /// <summary>Horizontal glyph width as a percentage of the selected font's normal width. The default is 100.</summary>
    public double HorizontalTextScaling {
        get => _rare?.HorizontalTextScaling ?? 100D;
        private set { if (_rare != null || value != 100D) EditRare().HorizontalTextScaling = value; }
    }

    /// <summary>Additional advance after each rendered glyph, as a physical length. The default is zero.</summary>
    /// <remarks>This advance is independent of <see cref="HorizontalTextScaling"/> and does not change glyph height.</remarks>
    public global::OfficeIMO.OfficeLength CharacterSpacing {
        get => _rare?.CharacterSpacing ?? default;
        private set { if (_rare != null || !value.Equals(default(global::OfficeIMO.OfficeLength))) EditRare().CharacterSpacing = value; }
    }

    internal PdfTextRun WithHorizontalTextScaling(double percentage) {
        Guard.Positive(percentage, nameof(percentage));
        if (InlineElement != null) return this;
        PdfTextRun copy = CopyRunFormattingTo(new PdfTextRun(Text, Bold, Underline, Color, Italic, Strikethrough, FontSize, StandardFont, LinkUri, LinkContents, Baseline, LinkDestinationName, TabLeader, TabAlignment, BackgroundColor, FontFamily, UnderlineStyle, StrikethroughStyle, DecorationColor));
        copy.HorizontalTextScaling = percentage;
        return copy;
    }

    internal PdfTextRun WithCharacterSpacing(global::OfficeIMO.OfficeLength spacing) {
        if (InlineElement != null) return this;
        PdfTextRun copy = CopyRunFormattingTo(new PdfTextRun(Text, Bold, Underline, Color, Italic, Strikethrough, FontSize, StandardFont, LinkUri, LinkContents, Baseline, LinkDestinationName, TabLeader, TabAlignment, BackgroundColor, FontFamily, UnderlineStyle, StrikethroughStyle, DecorationColor));
        copy.CharacterSpacing = spacing;
        return copy;
    }

    internal PdfTextRun WithSpacingFrom(PdfTextRun source) {
        HorizontalTextScaling = source.HorizontalTextScaling;
        CharacterSpacing = source.CharacterSpacing;
        ContributesLineBoxDescent = source.ContributesLineBoxDescent;
        IsLineBoxStrut = source.IsLineBoxStrut;
        BaselineShift = source.BaselineShift;
        Hyphenation = source.Hyphenation;
        LineBreakRules = source.LineBreakRules;
        Embedding = source.Embedding;
        IsLabel = source.IsLabel;
        Effects = source.Effects;
        FloatClearance = source.FloatClearance;
        ScriptLineBox = source.ScriptLineBox;
        PreservesPaintedGlyphs = source.PreservesPaintedGlyphs;
        RelativeTabStop = source.RelativeTabStop;
        FormField = source.FormField;
        FootnoteReference = source.FootnoteReference;
        LayoutAnchor = source.LayoutAnchor;
        SourceText = source.SourceText;
        PlannedFontFallback = source.PlannedFontFallback;
        // A copy with other text no longer shows the page number.
        if (source.PageNumber != null && Text == source.Text) {
            PageNumber = source.PageNumber;
            EndSpacing = source.EndSpacing;
        }
        return this;
    }

    internal PdfTextRun WithInheritedFontStyle(bool bold, bool italic) {
        if (InlineElement != null || ((!bold || Bold) && (!italic || Italic))) return this;
        return CopyRunFormattingTo(new PdfTextRun(Text, Bold || bold, Underline, Color, Italic || italic,
            Strikethrough, FontSize, StandardFont, LinkUri, LinkContents, Baseline, LinkDestinationName, TabLeader,
            TabAlignment, BackgroundColor, FontFamily, UnderlineStyle, StrikethroughStyle, DecorationColor));
    }

    private PdfTextRun CopyRunFormattingTo(PdfTextRun copy) {
        copy.FeatureSettings = FeatureSettings;
        copy.HorizontalOffset = HorizontalOffset;
        copy.TextDirection = TextDirection;
        copy.WithSpacingFrom(this);
        return copy;
    }
}
