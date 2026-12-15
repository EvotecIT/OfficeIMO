namespace OfficeIMO.Pdf;

public sealed partial class PdfTextRun {
    /// <summary>Text contains already-shaped glyph characters in left-to-right paint order.</summary>
    internal bool PreservesPaintedGlyphs { get; private set; }

    /// <summary>
    /// What the document says where this run paints a replacement, for copying, search and screen readers.
    /// The run holds one text element, so wrapping never divides it. Null when the painted text is the source text.
    /// </summary>
    internal string? SourceText {
        get => _rare?.SourceText;
        private set { if (_rare != null || value != null) EditRare().SourceText = value; }
    }

    internal PdfTextRun WithReplacedText(string paintedElement, string sourceText) {
        PdfTextRun copy = WithText(paintedElement);
        copy.SourceText = sourceText;
        return copy;
    }

    /// <summary>
    /// Preserves an upstream layout owner's contextual glyph forms and visual order.
    /// Logical source text remains the upstream owner's separate semantic contract.
    /// </summary>
    internal PdfTextRun WithPaintedGlyphPreservation(bool preservePaintedGlyphs = true) {
        if (InlineElement != null || PreservesPaintedGlyphs == preservePaintedGlyphs) return this;
        var copy = CopyRunFormattingTo(new PdfTextRun(Text, Bold, Underline, Color, Italic, Strikethrough,
            FontSize, StandardFont, LinkUri, LinkContents, Baseline, LinkDestinationName, TabLeader,
            TabAlignment, BackgroundColor, FontFamily, UnderlineStyle, StrikethroughStyle, DecorationColor));
        copy.PreservesPaintedGlyphs = preservePaintedGlyphs;
        return copy;
    }
}
