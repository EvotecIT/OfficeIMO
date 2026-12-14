using DocumentFormat.OpenXml;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using W = DocumentFormat.OpenXml.Wordprocessing;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    // Notes have no pages to break. A note table whose first paragraph inherits page-break-before from its style
    // passes note admission, so the note must still convert with the table in it.
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_NoteTableFirstRowPageBreakBeforeStillConverts(bool endnote) {
        using WordDocument source = CreateFootnoteDiagnosticDocument();
        const string styleId = "NoteBreakBefore";
        WordPartXml.EditStyles(source, _ => _.Append(
            new W.Style(new W.StyleName { Val = styleId },
                new W.BasedOn { Val = "Normal" },
                new W.StyleParagraphProperties(new W.PageBreakBefore())) {
                Type = W.StyleValues.Paragraph, StyleId = styleId, CustomStyle = true
            }));
        OpenXmlCompositeElement note = AddRichNoteFixture(source, endnote);
        W.Table table = CreateNoteTable(new[] { new[] { "NOTECELLA", "NOTECELLB" }, new[] { "NOTECELLC", "NOTECELLD" } }, repeatHeader: false);
        table.Descendants<W.Paragraph>().First().ParagraphProperties!.ParagraphStyleId = new W.ParagraphStyleId { Val = styleId };
        note.Append(table, new W.Paragraph(RichNoteRun("NOTEAFTER")));
        CommitRichNote(source, endnote, note);
        Assert.Empty(source.ValidateDocument());

        using WordDocument document = WordDocument.Load(new MemoryStream(source.ToBytes()));
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(FootnoteDiagnosticOptions()).ToBytes());
        string text = string.Concat(pdf.GetPages().Select(_ => _.Text));
        Assert.Contains("INITIALNOTE", text);
        Assert.Contains("NOTECELLA", text);
        Assert.Contains("NOTECELLD", text);
    }
}
