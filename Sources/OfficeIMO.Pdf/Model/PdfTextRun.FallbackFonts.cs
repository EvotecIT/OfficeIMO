namespace OfficeIMO.Pdf;

public sealed partial class PdfTextRun {
    internal PdfEmbeddedFontFallbackCandidate? PlannedFontFallback {
        get => _rare?.PlannedFontFallback;
        private set { if (_rare != null || value != null) EditRare().PlannedFontFallback = value; }
    }

    internal PdfTextRun WithPlannedFontFallback(PdfEmbeddedFontFallbackCandidate? candidate) {
        PlannedFontFallback = candidate;
        return this;
    }

    internal PdfTextRun WithoutFontFamily() => CopyRunFormattingTo(new PdfTextRun(Text, Bold, Underline, Color, Italic,
        Strikethrough, FontSize, StandardFont, LinkUri, LinkContents, Baseline, LinkDestinationName,
        TabLeader, TabAlignment, BackgroundColor, null, UnderlineStyle, StrikethroughStyle, DecorationColor));

    // Resolve the plan before wrapping so the ordinary named-font path measures
    // and paints the same resource, while preserving all other run metadata.
    internal PdfTextRun WithResolvedFallbackFontFamily(string familyName) {
        familyName = OfficeIMO.Drawing.OfficeFontFamilyParser.SerializeLiteral(familyName);
        PdfTextRun copy = CopyRunFormattingTo(new PdfTextRun(Text, Bold, Underline, Color, Italic,
            Strikethrough, FontSize, StandardFont, LinkUri, LinkContents, Baseline, LinkDestinationName,
            TabLeader, TabAlignment, BackgroundColor, familyName, UnderlineStyle, StrikethroughStyle, DecorationColor));
        copy.PlannedFontFallback = null;
        return copy;
    }
}
