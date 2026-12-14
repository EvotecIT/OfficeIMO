using OfficeIMO.Word;
using OfficeIMO.Word.OpenXml;
using OfficeIMO.Word.Pdf;
using UglyToad.PdfPig.Content;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using W = DocumentFormat.OpenXml.Wordprocessing;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    /// <summary>
    /// Word ignores page-break-before inside footnotes and endnotes: a note paragraph whose style
    /// sets it stays with the rest of its note, on the page the note starts on.
    /// </summary>
    [Theory]
    [InlineData(false, false)]
    [InlineData(true, false)]
    [InlineData(false, true)]
    [InlineData(true, true)]
    public void SaveAsPdf_NoteParagraphStylePageBreakBeforeStartsNoPage(bool endnote, bool hiddenMark) {
        using WordDocument source = CreateFootnoteDiagnosticDocument();
        WordPartXml.EditStyles(source, styles => styles.Append(
            new W.Style(new W.StyleName { Val = "Note page break" }, new W.StyleParagraphProperties(new W.PageBreakBefore())) {
                Type = W.StyleValues.Paragraph, StyleId = "NotePageBreak" }));
        AddRichNoteFixture(source, endnote, note => {
            var properties = new W.ParagraphProperties(new W.ParagraphStyleId { Val = "NotePageBreak" });
            // A hidden paragraph mark takes the paragraph through the joined-paragraph path instead.
            if (hiddenMark) properties.Append(new W.ParagraphMarkRunProperties(new W.Vanish()));
            note.Append(new W.Paragraph(properties, RichNoteRun("NOTEBREAK")));
            if (hiddenMark) note.Append(new W.Paragraph(RichNoteRun("NOTEJOIN")));
        });
        Assert.Empty(source.ValidateDocument());

        using var pdf = PdfPigDocument.Open(source.ToPdf(FootnoteDiagnosticOptions()).ToBytes());

        Page page = Assert.Single(pdf.GetPages());
        Letter[] letters = page.Letters.ToArray();
        Letter[] initial = FindRichNoteToken(letters, "INITIALNOTE");
        Letter[] styled = FindRichNoteToken(letters, "NOTEBREAK");
        Assert.True(styled[0].StartBaseLine.Y < initial[0].StartBaseLine.Y,
            "The styled paragraph must follow the first note paragraph on the same page.");
        if (hiddenMark) {
            Letter[] joined = FindRichNoteToken(letters, "NOTEJOIN");
            Assert.Equal(styled[0].StartBaseLine.Y, joined[0].StartBaseLine.Y, 3);
        }
    }
}
