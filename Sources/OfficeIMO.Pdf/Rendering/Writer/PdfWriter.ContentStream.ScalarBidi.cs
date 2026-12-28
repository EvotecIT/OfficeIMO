namespace OfficeIMO.Pdf;

internal sealed partial class ContentStreamBuilder {
    /// <summary>Whether the text being written is part of right-to-left text, so its numbers and brackets belong to that.</summary>
    internal bool HasRightToLeftLetters { get; set; }

    // Readers put painted text in reading order themselves, and turn the letters of a replacement text around with it.
    // So text with right-to-left letters has no replacement for a whole run. Each direction gets its own show operator,
    // its glyphs name their letters, and only a letter that its glyphs cannot name gets a replacement text.
    private void WriteDirectionalGlyphs(IReadOnlyList<PdfGlyphInfo> glyphs, PdfTextShowCommand command, double fontSize, double textRise) {
        T._showsRightToLeft = true;
        for (int start = 0; start < glyphs.Count;) {
            int end = PdfGlyphClusters.EndOfDirection(glyphs, start);
            T._showEnd = -1;
            WriteLogicalGlyphs(glyphs, command, fontSize, textRise, start, end, directional: true);
            start = end;
        }
        T._showEnd = -1;
    }
}
