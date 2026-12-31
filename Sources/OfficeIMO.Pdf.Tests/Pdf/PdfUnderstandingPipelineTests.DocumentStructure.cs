using System.Linq;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

/// <summary>What pages are made of besides tables: headings, paragraphs, captions, lists and running text.</summary>
public partial class PdfUnderstandingPipelineTests {
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void HeadingLinesOfOneStructureElementReadAsOneHeading(bool named) {
        // The type of a structure element is optional; its role and its parent say what it is.
        PdfLogicalPage page = Assert.Single(PdfDocument.Load(WithElementTypes(CreateWrappedTaggedHeadingPdf(), named)).Read().Pages);

        PdfLogicalHeading heading = Assert.Single(page.Headings);
        Assert.Equal("Wrapped tagged heading title", heading.Text);
        Assert.Equal(2, heading.Level);
        Assert.Equal("Body paragraph", Assert.Single(page.Paragraphs).Text);
    }

    [Fact]
    public void WidelySpacedLinesOfOneTaggedParagraphStayTogether() {
        const string content =
            "/P << /MCID 0 >> BDC BT /F1 12 Tf 72 700 Td (Every line of this paragraph stands) Tj 0 -26 Td (well apart from the one above it) Tj ET EMC\n" +
            "/P << /MCID 1 >> BDC BT /F1 12 Tf 72 648 Td (The next paragraph has the same spacing) Tj ET EMC\n";

        PdfLogicalPage page = Assert.Single(PdfDocument.Load(CreatePages(new[] { content })).Read().Pages);

        Assert.Equal(new[] {
            "Every line of this paragraph stands well apart from the one above it",
            "The next paragraph has the same spacing"
        }, page.Paragraphs.Select(static paragraph => paragraph.Text));
    }

    [Fact]
    public void LabelledCaptionTaggedAsAParagraphStaysACaption() {
        byte[] pdf = BuildClassicPdf(
            "<< /Type /Catalog /Pages 2 0 R /StructTreeRoot 6 0 R /MarkInfo << /Marked true >> >>",
            "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 300 300] /StructParents 0 " +
                "/Resources << /XObject << /Im0 5 0 R >> /Font << /F1 9 0 R >> >> /Contents 4 0 R >>",
            BuildStreamBody(string.Empty,
                "q 120 0 0 60 72 180 cm /Figure << /MCID 0 >> BDC /Im0 Do EMC Q\n" +
                "/P << /MCID 1 >> BDC BT /F1 9 Tf 80 168 Td (Figure 4. Sales by region) Tj ET EMC\n"),
            "<< /Type /XObject /Subtype /Image /Width 1 /Height 1 /ColorSpace /DeviceRGB " +
                "/BitsPerComponent 8 /Filter /ASCIIHexDecode /Length 7 >>\nstream\nFF0000>\nendstream",
            "<< /Type /StructTreeRoot /K [7 0 R 8 0 R] >>",
            "<< /Type /StructElem /S /Figure /P 6 0 R /Pg 3 0 R /K 0 >>",
            "<< /Type /StructElem /S /P /P 6 0 R /Pg 3 0 R /K 1 >>",
            "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>");

        Assert.Equal("Figure 4. Sales by region", Assert.Single(Assert.Single(PdfDocument.Load(pdf).Read().Pages).Captions).Text);
    }

    [Theory]
    [InlineData("Div", 0)]
    // Without a division in between, the paragraph is the text of the heading.
    [InlineData("H1", 1)]
    public void HeadingAroundADivisionDoesNotMakeItsParagraphsHeadings(string inner, int headings) {
        byte[] pdf = BuildClassicPdf(
            "<< /Type /Catalog /Pages 2 0 R /StructTreeRoot 6 0 R /MarkInfo << /Marked true >> >>",
            "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /StructParents 0 /Resources << /Font << /F1 5 0 R >> >> /Contents 4 0 R >>",
            BuildStreamBody(string.Empty, "/P << /MCID 0 >> BDC BT /F1 12 Tf 72 700 Td (Plain text of the document) Tj ET EMC\n"),
            "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
            "<< /Type /StructTreeRoot /K [7 0 R] >>",
            "<< /Type /StructElem /S /H /P 6 0 R /K [8 0 R] >>",
            "<< /Type /StructElem /S /" + inner + " /P 7 0 R /K [9 0 R] >>",
            "<< /Type /StructElem /S /P /P 8 0 R /Pg 3 0 R /K 0 >>");

        Assert.Equal(headings, Assert.Single(PdfDocument.Load(pdf).Read().Pages).Headings.Count);
    }

    /// <summary>Keeps or blanks the optional type of every structure element, at the same length so offsets stay valid.</summary>
    private static byte[] WithElementTypes(byte[] pdf, bool named) {
        const string type = "/Type /StructElem";
        string content = PdfEncoding.Latin1GetString(pdf);
        Assert.Contains(type, content, StringComparison.Ordinal);
        return named ? pdf : PdfEncoding.Latin1GetBytes(content.Replace(type, new string(' ', type.Length)));
    }
}
