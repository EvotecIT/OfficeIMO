namespace OfficeIMO.Pdf;

internal sealed partial class ContentStreamBuilder {
    /// <summary>
    /// Shows text that the font's plain-text tables shape, with the operators <see cref="ShowText"/> writes for its glyph
    /// run. Returns false, having written nothing, when the text needs that run.
    /// </summary>
    internal bool TryShowPlainText(string text, PdfTrueTypeFontProgram font, PdfTextShapingMode mode, double fontSize) {
        if (HasRightToLeftLetters || fontSize <= 0 || double.IsNaN(fontSize) || double.IsInfinity(fontSize) ||
            !font.TryGetPlainTextCodes(text, mode, out PdfPlainText plain, out int[] codes)) return false;
        SyncTextState();
        UseSelectedFontSize();
        double total = 0D;
        OpenShow(fontSize);
        for (int index = 0; index < text.Length; index++) {
            int advance = plain.GetAdvance(text, index);
            ShowGlyphElement(codes[text[index] - ' ']);
            ShowNumberElement(plain.GetWidth(text[index]) - advance);
            total += advance;
        }
        CloseShow();
        AdvanceTrackedText(total * fontSize / 1000D + text.Length * T._textCharacterSpacing);
        return true;
    }
}
