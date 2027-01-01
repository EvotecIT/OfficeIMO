using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using UglyToad.PdfPig.Content;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class WordPdfWordLayoutTests {
    // A group in the line of a header paragraph shows its words there, beside a table and inside one, as in the body.
    [Theory]
    [InlineData("none", null)]
    [InlineData("before", null)]
    [InlineData("around", null)]
    [InlineData("none", "LEAD")]
    [InlineData("before", "LEAD")]
    [InlineData("around", "LEAD")]
    public void SaveAsPdf_HeaderGroupInALineShowsItsText(string table, string? lead) {
        string Story() {
            string line = Paragraph(null, 240, (lead == null ? null : $"<w:t>{lead}</w:t></w:r><w:r>") + InlineGroup(100D, "<w:r><w:t>GROUPED</w:t></w:r>"));
            string cells = table == "around" ? line : Paragraph("CELL", 240);
            return table == "none" ? line : Table(300D, Row(Cell(300D, cells))) + (table == "around" ? "<w:p/>" : line);
        }
        using PdfPigDocument header = Render(Paragraph("BODY", 240), header: Story());
        using PdfPigDocument body = Render(Story());
        double Offset(PdfPigDocument pdf) => Baseline(pdf, "GROUPED") - (lead == null ? 0D : Baseline(pdf, lead));
        double Left(PdfPigDocument pdf) => pdf.GetPage(1).GetWords().Single(word => word.Text == "GROUPED").Letters[0].StartBaseLine.X;
        Assert.Equal(Left(body), Left(header), 0.1D);
        if (lead != null) Assert.Equal(Offset(body), Offset(header), 0.1D);
        Assert.True(Baseline(header, "BODY") < Baseline(header, "GROUPED"));
    }

    // The words of a group in a header cell are drawn, so the export has nothing to report about them.
    [Fact]
    public void SaveAsPdf_HeaderGroupInACellIsNotReported() {
        string line = Paragraph(null, 240, InlineGroup(100D, "<w:r><w:t>GROUPED</w:t></w:r>"));
        using WordDocument document = Load(Paragraph("BODY", 240), header: Table(300D, Row(Cell(300D, line))) + "<w:p/>");
        Assert.Empty(document.ConvertToPdfWithEvidence().Warnings);
    }

    // The groups of a header line do not join the structure of a tagged PDF, which the body's own groups do.
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void SaveAsPdf_HeaderGroupInALineStaysOutOfTheStructureOfATaggedPdf(bool header) {
        string line = Paragraph(null, 240, InlineGroup(100D, "<w:r><w:t>GROUPED</w:t></w:r>"));
        byte[] bytes = header ? RenderTagged(Paragraph("BODY", 240), line) : RenderTagged(Paragraph("BODY", 240) + line);
        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        Assert.Single(pdf.GetPage(1).GetWords(), word => word.Text == "GROUPED");
        // Only BODY is content of the page itself.
        int content = PdfInspector.Inspect(bytes).TaggedContent!.StructureElements.Sum(element => element.MarkedContentReferenceCount);
        Assert.Equal(header, content == 1);
    }

    // A page number in such a group counts the page that shows it.
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_HeaderGroupInALineCountsItsPages(bool table) {
        string line = Paragraph(null, 240, InlineGroup(100D, "<w:r><w:t xml:space=\"preserve\">NO </w:t></w:r><w:fldSimple w:instr=\" PAGE \"><w:r><w:t>7</w:t></w:r></w:fldSimple>"));
        using PdfPigDocument pdf = Render(Paragraph("BODY", 240) + "<w:p><w:r><w:br w:type=\"page\"/></w:r></w:p>" + Paragraph("NEXT", 240),
            header: (table ? Table(300D, Row(Cell(300D, Paragraph("CELL", 240)))) : string.Empty) + line);
        string Number(int page) => pdf.GetPage(page).GetWords().SkipWhile(word => word.Text != "NO").Skip(1).First().Text;
        Assert.Equal(new[] { "1", "2" }, new[] { Number(1), Number(2) });
    }

    // A content control in a frame's line leaves the frame where it stands, and the text that follows goes on without it.
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_FrameWithAContentControlKeepsItsPlace(bool header) {
        string Story(string content) => "<w:p><w:pPr><w:framePr w:wrap=\"around\" w:hAnchor=\"page\" w:x=\"6000\" w:y=\"1200\"/></w:pPr>" + content + "</w:p>" + Exact("AFTER", 20D);
        const string run = "<w:r><w:t>STATUS</w:t></w:r>";
        string control = "<w:sdt><w:sdtPr><w:text/></w:sdtPr><w:sdtContent>" + run + "</w:sdtContent></w:sdt>";
        string[] Places(string content) {
            using PdfPigDocument pdf = header ? Render(Exact("BODY", 20D), header: Story(content)) : Render(Story(content));
            return pdf.GetPage(1).GetWords().Select(word => $"{word.Text} {word.Letters[0].StartBaseLine.X:0.0} {word.Letters[0].StartBaseLine.Y:0.0}").ToArray();
        }
        Assert.Equal(Places(run), Places(control));
        Assert.Contains(Places(control), place => place.StartsWith("STATUS 300", StringComparison.Ordinal));
    }
}
