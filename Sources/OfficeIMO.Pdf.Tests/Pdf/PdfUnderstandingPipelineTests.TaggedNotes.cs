using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Pdf;
using OfficeIMO.Pdf.Word;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public partial class PdfUnderstandingPipelineTests {
    [Theory]
    [InlineData("First note", "and goes on over the page", true)]
    [InlineData("First note", "a) Tj (nd goes on over the page", true)]
    [InlineData("First note", "085 more words", true)]
    [InlineData("First note.", "085 more words", false)]
    [InlineData("First note", "2 Separate note", false)]
    [InlineData("First note", "* Separate note", false)]
    public void TaggedNoteOnTheNextPageContinuesAnEarlierNoteOnlyWithoutAMarkOfItsOwn(string firstNote, string text, bool continues) {
        using WordprocessingDocument word = ConvertNotesToWord(text, firstNote);
        text = text.Replace(") Tj (", string.Empty);
        string note = NormalFootnote(word).InnerText, body = word.MainDocumentPart!.Document!.Body!.InnerText;

        Assert.Contains("First note", note, StringComparison.Ordinal);
        Assert.Equal(continues, note.Contains(text, StringComparison.Ordinal));
        Assert.Equal(!continues, body.Contains(text, StringComparison.Ordinal));
    }

    [Fact]
    public void LinkInATaggedNoteStaysALinkInTheWordFootnote() {
        using WordprocessingDocument word = ConvertNotesToWord("2 Separate note");

        Hyperlink link = Assert.Single(NormalFootnote(word).Descendants<Hyperlink>());
        Assert.Contains("First note", link.InnerText, StringComparison.Ordinal);
        Assert.Equal("https://officeimo.com/notes",
            word.MainDocumentPart!.FootnotesPart!.HyperlinkRelationships.Single(relationship => relationship.Id == link.Id).Uri.OriginalString);
    }

    private static Footnote NormalFootnote(WordprocessingDocument word) => Assert.Single(
        word.MainDocumentPart!.FootnotesPart!.Footnotes!.Elements<Footnote>(),
        note => note.Type == null || note.Type.Value == FootnoteEndnoteValues.Normal);

    private static WordprocessingDocument ConvertNotesToWord(string secondPageNote, string firstNote = "First note") {
        string first = "/P << /MCID 0 >> BDC BT /F1 12 Tf 50 700 Td (Body text) Tj ET EMC\n" +
            "/Reference << /MCID 1 >> BDC BT /F1 7 Tf 103 705 Td (1) Tj ET EMC\n" +
            "/Note << /MCID 2 >> BDC BT /F1 10 Tf 50 80 Td (1 " + firstNote + ") Tj ET EMC\n";
        string second = "/P << /MCID 0 >> BDC BT /F1 12 Tf 50 700 Td (Later text) Tj ET EMC\n" +
            "/Note << /MCID 1 >> BDC BT /F1 10 Tf 50 80 Td (" + secondPageNote + ") Tj ET EMC\n";
        const string page = "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F1 7 0 R >> >> ";
        byte[] pdf = BuildClassicPdf(new[] {
            "<< /Type /Catalog /Pages 2 0 R /MarkInfo << /Marked true >> /StructTreeRoot 8 0 R >>",
            "<< /Type /Pages /Kids [3 0 R 4 0 R] /Count 2 >>",
            page + "/Contents 5 0 R /StructParents 0 /Annots [16 0 R] >>",
            page + "/Contents 6 0 R /StructParents 1 >>",
            "<< /Length " + first.Length + " >>\nstream\n" + first + "endstream",
            "<< /Length " + second.Length + " >>\nstream\n" + second + "endstream",
            "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
            "<< /Type /StructTreeRoot /K [9 0 R] /ParentTree 15 0 R /ParentTreeNextKey 2 >>",
            "<< /Type /StructElem /S /Document /P 8 0 R /K [10 0 R 13 0 R] >>",
            "<< /Type /StructElem /S /P /P 9 0 R /Pg 3 0 R /K [0 11 0 R 12 0 R] >>",
            "<< /Type /StructElem /S /Reference /P 10 0 R /Pg 3 0 R /K 1 >>",
            "<< /Type /StructElem /S /Note /P 10 0 R /Pg 3 0 R /K 2 >>",
            "<< /Type /StructElem /S /P /P 9 0 R /Pg 4 0 R /K [0 14 0 R] >>",
            "<< /Type /StructElem /S /Note /P 13 0 R /Pg 4 0 R /K 1 >>",
            "<< /Nums [0 [10 0 R 11 0 R 12 0 R] 1 [13 0 R 14 0 R]] >>",
            "<< /Type /Annot /Subtype /Link /Rect [57 76 110 92] /Border [0 0 0] /A << /S /URI /URI (https://officeimo.com/notes) >> >>"
        });
        using PdfDocument document = PdfDocument.Load(new MemoryStream(pdf));
        using OfficeIMO.Word.WordDocument word = document.ToWord();
        return WordprocessingDocument.Open(new MemoryStream(word.ToBytes()), false);
    }
}
