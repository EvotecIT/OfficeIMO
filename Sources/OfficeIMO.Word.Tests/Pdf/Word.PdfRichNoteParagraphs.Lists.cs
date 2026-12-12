using DocumentFormat.OpenXml;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using W = DocumentFormat.OpenXml.Wordprocessing;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_DirectNoteListRetainsCanonicalMarkersAndContinuationIndent(bool endnote) {
        using WordDocument source = CreateFootnoteDiagnosticDocument();
        OpenXmlCompositeElement note = AddRichNoteFixture(source, endnote);
        note.RemoveAllChildren();
        WordList list = source.AddList(WordListStyle.Numbered);
        WordParagraph first = list.AddItem("FIRSTITEM");
        WordParagraph second = list.AddItem("SECONDITEM");
        WordParagraph third = list.AddItem("THIRDITEM");
        foreach (WordParagraph item in new[] { first, second, third }) {
            W.Paragraph moved = (W.Paragraph)item.Xml().CloneNode(true);
            if (ReferenceEquals(item, first)) moved.InsertAfter(NoteBodyMarker(endnote), moved.ParagraphProperties!);
            note.Append(moved);
        }
        WordPartXml.EditBody(source, body => {
            foreach (W.Paragraph item in body.Elements<W.Paragraph>()
                .Where(paragraph => paragraph.InnerText is "FIRSTITEM" or "SECONDITEM" or "THIRDITEM").ToList()) item.Remove();
        });
        CommitRichNote(source, endnote, note);
        Assert.Empty(source.ValidateDocument());
        using WordDocument document = WordDocument.Load(new MemoryStream(source.ToBytes()));
        string NotesXml() => (endnote ? (OpenXmlElement)WordPartXml.Endnotes(document)! : WordPartXml.Footnotes(document)!).OuterXml;
        string original = NotesXml();
        var result = document.ConvertToPdfWithEvidence(FootnoteDiagnosticOptions());
        using var pdf = PdfPigDocument.Open(result.ToBytes());
        string text = string.Concat(pdf.GetPages().Select(page => page.Text));
        Assert.Contains("1.", text, StringComparison.Ordinal);
        Assert.Contains("2.", text, StringComparison.Ordinal);
        Assert.Contains("3.", text, StringComparison.Ordinal);
        var letters = pdf.GetPages().SelectMany(page => page.Letters).ToArray();
        FindRichNoteToken(letters, "FIRSTITEM");
        var middle = FindRichNoteToken(letters, "SECONDITEM");
        var last = FindRichNoteToken(letters, "THIRDITEM");
        Assert.Equal(middle[0].StartBaseLine.X, last[0].StartBaseLine.X, 3);
        Assert.True(middle[0].StartBaseLine.Y > last[0].StartBaseLine.Y);
        Assert.DoesNotContain(result.Warnings, warning => warning.Code is
            "native-footnote-placement-approximated" or "native-endnote-content-approximated");
        Assert.Equal(original, NotesXml());
    }

    [Fact]
    public void SaveAsPdf_HeadingStyleInsideAnEndnoteRetainsSourceTypographyAsNoteParagraphFlow() {
        using WordDocument source = CreateFootnoteDiagnosticDocument();
        OpenXmlCompositeElement note = AddRichNoteFixture(source, endnote: true);
        WordPartXml.EditStyles(source, styles => styles.Append(new W.Style(
            new W.StyleName { Val = "Note heading" }, new W.StyleParagraphProperties(new W.OutlineLevel { Val = 0 }),
            new W.StyleRunProperties(new W.Bold(), new W.Color { Val = "803040" }, new W.FontSize { Val = "32" })) {
                Type = W.StyleValues.Paragraph, StyleId = "NoteHeading" }));
        note.RemoveAllChildren();
        note.Append(new W.Paragraph(new W.ParagraphProperties(new W.ParagraphStyleId { Val = "NoteHeading" }),
            NoteBodyMarker(endnote: true), RichNoteRun("HEADINGNOTE")), new W.Paragraph(RichNoteRun("FOLLOWINGNOTE")));
        CommitRichNote(source, true, note);
        Assert.Empty(source.ValidateDocument());
        string original = note.OuterXml;
        using var pdf = PdfPigDocument.Open(source.ToPdf(FootnoteDiagnosticOptions()).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        var letters = pdf.GetPages().SelectMany(page => page.Letters).ToArray();
        var heading = FindRichNoteToken(letters, "HEADINGNOTE");
        var following = FindRichNoteToken(letters, "FOLLOWINGNOTE");
        Assert.All(heading, letter => {
            Assert.Contains("Bold", letter.FontName, StringComparison.OrdinalIgnoreCase);
            Assert.Equal(16D, letter.PointSize, 3);
            Assert.Equal(128D / 255D, letter.Color.ToRGBValues().Item1, 3);
        });
        Assert.True(heading[0].StartBaseLine.Y > following[0].StartBaseLine.Y);
        Assert.True(heading[0].PointSize > following[0].PointSize);
        Assert.Equal(original, note.OuterXml);
    }
}
