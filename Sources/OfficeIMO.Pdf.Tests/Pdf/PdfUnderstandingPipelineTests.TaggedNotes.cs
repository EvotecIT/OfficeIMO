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
    public void TaggedNotesBecomeMarkdownFootnotesWithTheirContinuations() {
        using PdfDocument document = PdfDocument.Load(new MemoryStream(BuildNotesPdf("and goes on over the page", "First note")));
        var linked = new PdfLogicalMarkdownOptions { IncludeLinkAnnotations = true, PageSeparator = "***" };

        Assert.Equal(new[] { "Body text[^1]", "***", "Later text", "[^1]: [First note](https://officeimo.com/notes) and goes on over the page" },
            Blocks(document.ExtractMarkdown(linked)));

        // A page on its own has no place for text from other pages, and its labels stay unique when pages are joined.
        PdfDocumentReadResult read = document.Read();
        Assert.Equal(new[] { "Body text[^1-1]", "[^1-1]: First note" }, Blocks(read.Pages[0].ExtractMarkdown()));
        Assert.Equal(new[] { "Later text", "and goes on over the page" }, Blocks(read.Pages[1].ExtractMarkdown()));
    }

    [Theory]
    [InlineData(new[] { 2, 1 }, "[^1]: and goes on over the page", "    First note")]
    [InlineData(new[] { 1, 1, 2 }, "[^1]: First note and goes on over the page")]
    public void ANoteIsWrittenOnceWithoutItsPrintedMarkForAnyPageSelection(int[] pages, params string[] expected) {
        using PdfDocument document = PdfDocument.Load(new MemoryStream(BuildNotesPdf("and goes on over the page", "First note")));
        PdfDocumentReadResult read = document.Read();

        string markdown = PdfLogicalMarkdownExtensions.RenderPages(pages.Select(number => read.Pages[number - 1]).ToArray(), null);

        Assert.Equal(expected, Blocks(markdown).Where(static block => block.StartsWith("[^", StringComparison.Ordinal) || block.StartsWith("    ", StringComparison.Ordinal)));
    }

    [Theory]
    [InlineData("(1) Tj (999 participants) Tj", "1999 participants")]
    [InlineData("(1.5 million) Tj", "1.5 million")]
    [InlineData("(1\\)2024 participants) Tj", "2024 participants")]
    [InlineData("(1 .NET reference) Tj", ".NET reference")]
    [InlineData("(1. First note) Tj", "First note")]
    [InlineData("(\\(1\\) First note) Tj", "First note")]
    [InlineData("(\\(12\\) First note) Tj", "(12) First note")]
    [InlineData("/F1 6 Tf (1) Tj /F1 10 Tf (999 participants) Tj", "999 participants")]
    public void OnlyAPrintedMarkIsTakenFromTheTextOfANote(string note, string expected) {
        const string body = "/P << /MCID 0 >> BDC BT /F1 12 Tf 50 700 Td (Body text) Tj ET EMC\n" +
            "/Reference << /MCID 1 >> BDC BT /F1 7 Tf 103 705 Td (1) Tj ET EMC\n";
        // The next note prints its mark in the same way.
        string next = note.StartsWith("(\\(", StringComparison.Ordinal) ? "\\(2\\) Separate note" : "2 Separate note";
        using PdfDocument document = PdfDocument.Load(new MemoryStream(BuildNotesPdf(body, note, next)));

        Assert.Contains("[^1]: " + expected, Blocks(document.ExtractMarkdown()));
        using OfficeIMO.Word.WordDocument converted = document.ToWord();
        using WordprocessingDocument word = WordprocessingDocument.Open(new MemoryStream(converted.ToBytes()), false);
        Assert.Equal(expected, NormalFootnote(word).InnerText.Trim());
    }

    [Theory]
    // The mark stands at the left end of a right-to-left line, which is where the line ends.
    [InlineData("/P << /MCID 0 >> BDC BT /F1 12 Tf 50 700 Td /Span << /ActualText <FEFF05D205D3> >> BDC (ab) Tj EMC ( ) Tj /Span << /ActualText <FEFF05D005D1> >> BDC (cd) Tj EMC ET EMC\n" +
        "/Reference << /MCID 1 >> BDC BT /F1 7 Tf 45 705 Td (1) Tj ET EMC\n", "57 76 110 92", "\u05D0\u05D1 \u05D2\u05D3[^1]")]
    [InlineData("/P << /MCID 0 >> BDC BT /F1 12 Tf 50 700 Td (Read ) Tj ET EMC\n/Reference << /MCID 1 >> BDC BT /F1 12 Tf 80.7 700 Td (1) Tj ET EMC\n" +
        "/P << /MCID 0 >> BDC BT /F1 12 Tf 87.4 700 Td (\\(example\\)) Tj ET EMC\n", "48 696 87 712", "[Read[^1]](https://officeimo.com/notes)\\(example)")]
    public void AMarkIsWrittenWhereItIsReadOnItsLine(string body, string linkArea, string expected) {
        using PdfDocument document = PdfDocument.Load(new MemoryStream(BuildNotesPdf(body, "(1 First note) Tj", "2 Separate note", linkArea)));

        Assert.Contains(expected, Blocks(document.ExtractMarkdown(new PdfLogicalMarkdownOptions { IncludeLinkAnnotations = true })));
    }

    [Theory]
    [InlineData("richnote-two-notes-one-page", "FIRST REFERENCE[^1] FIRST TAIL", "SECOND REFERENCE[^2] SECOND TAIL",
        "[^1]: NOTE FIRST LINE", "    NOTE FIRST LAST", "[^2]: NOTE SECOND LINE")]
    // The printed mark stands right against the text of this note.
    [InlineData("continuation-notice-compat15-short-note", "LONG REFERENCE[^1] REFERENCE TAIL", "[^1]: NOTE SHORT BODY")]
    public void NotesInAWordPdfBecomeMarkdownFootnotes(string file, params string[] expected) {
        using PdfDocument document = PdfDocument.Load(Path.Combine(AppContext.BaseDirectory, "Footnotes", file + ".microsoft-word.pdf"));

        Assert.Equal(expected, Blocks(document.ExtractMarkdown()).Where(static block => block.Contains("[^") || block.StartsWith("    ", StringComparison.Ordinal)));
    }

    private static string[] Blocks(string markdown) =>
        markdown.Replace("\r\n", "\n").Split(new[] { "\n\n" }, StringSplitOptions.RemoveEmptyEntries);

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
        using PdfDocument document = PdfDocument.Load(new MemoryStream(BuildNotesPdf(secondPageNote, firstNote)));
        using OfficeIMO.Word.WordDocument word = document.ToWord();
        return WordprocessingDocument.Open(new MemoryStream(word.ToBytes()), false);
    }

    private static byte[] BuildNotesPdf(string secondPageNote, string firstNote) => BuildNotesPdf(
        "/P << /MCID 0 >> BDC BT /F1 12 Tf 50 700 Td (Body text) Tj ET EMC\n" +
        "/Reference << /MCID 1 >> BDC BT /F1 7 Tf 103 705 Td (1) Tj ET EMC\n", "(1 " + firstNote + ") Tj", secondPageNote);

    private static byte[] BuildNotesPdf(string body, string note, string secondPageNote, string linkArea = "57 76 110 92") {
        string first = body + "/Note << /MCID 2 >> BDC BT /F1 10 Tf 50 80 Td " + note + " ET EMC\n";
        string second = "/P << /MCID 0 >> BDC BT /F1 12 Tf 50 700 Td (Later text) Tj ET EMC\n" +
            "/Note << /MCID 1 >> BDC BT /F1 10 Tf 50 80 Td (" + secondPageNote + ") Tj ET EMC\n";
        const string page = "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F1 7 0 R >> >> ";
        return BuildClassicPdf(new[] {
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
            "<< /Type /Annot /Subtype /Link /Rect [" + linkArea + "] /Border [0 0 0] /A << /S /URI /URI (https://officeimo.com/notes) >> >>"
        });
    }
}
