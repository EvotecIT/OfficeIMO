using System.Text;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public class PdfMarkdownRepeatedPictureTests {
    private const string Logo = "40 0 0 40 50 730";
    private const string SideBanner = "40 0 0 792 0 0";
    private const string Background = "612 0 0 792 0 0";
    private const string ListIcon = "10 0 0 10 180 480";
    private const string TopFigure = "200 0 0 60 200 480";

    [Theory]
    [InlineData(Logo, 1)]
    [InlineData("40 0 0 20 50 10", 1)]
    [InlineData(SideBanner, 1)]
    [InlineData(Background, 1)]
    [InlineData(ListIcon, 3)]
    [InlineData(TopFigure, 3)]
    public void PictureAroundTheBodyIsEmbeddedOnceAndPictureInTheBodyEveryTime(string matrix, int expected) {
        using PdfDocument document = PdfDocument.Load(BuildPages(page => Draw(matrix)));
        PdfDocumentReadResult read = document.Read();

        string markdown = read.ExtractMarkdown();

        Assert.Equal(expected, CountPictures(markdown));
        Assert.Equal(1, CountPictures(markdown.Substring(0, markdown.IndexOf("\n---", StringComparison.Ordinal))));
        Assert.Contains("Body of page 3", markdown, StringComparison.Ordinal);
        Assert.Equal(markdown, document.ExtractMarkdown());
        Assert.All(read.Pages, static page => Assert.Equal(1, CountPictures(page.ExtractMarkdown())));
    }

    [Fact]
    public void PictureInAnotherPlaceWithOtherBytesOrWithAlternativeTextIsKept() {
        Assert.Equal(3, CountPictures(Read(page => Draw("40 0 0 40 " + (50 + page * 20) + " 730"))));
        Assert.Equal(2, CountPictures(Read(page => Draw(Logo, page == 3 ? "Im2" : "Im1"))));
        Assert.Equal(2, CountPictures(Read(page => Draw(Logo, page == 2 ? "Im2" : "Im1"))));
        Assert.Equal(3, CountPictures(Read(page => "/Figure <</MCID 0>> BDC " + Draw(Logo) + " EMC", figureText: "Company logo")));
    }

    [Fact]
    public void IconBesideTheFirstLineNearThePageTopIsKept() =>
        Assert.Equal(3, CountPictures(Read(page => Draw("10 0 0 10 180 650"), firstLine: 650)));

    private static string Read(Func<int, string> picture, string? figureText = null, int firstLine = 470) {
        using PdfDocument document = PdfDocument.Load(BuildPages(picture, figureText, firstLine));
        return document.ExtractMarkdown();
    }

    private static string Draw(string matrix, string name = "Im1") => "q " + matrix + " cm /" + name + " Do Q";

    private static int CountPictures(string markdown) => markdown.Split(new[] { "](data:image/" }, StringSplitOptions.None).Length - 1;

    /// <summary>Three Letter pages with a few lines of text, between 400 and 500 points unless told otherwise.</summary>
    private static byte[] BuildPages(Func<int, string> picture, string? figureText = null, int firstLine = 470) {
        var objects = new List<string> {
            "<< /Type /Catalog /Pages 2 0 R " + (figureText is null ? string.Empty : "/MarkInfo << /Marked true >> /StructTreeRoot 12 0 R ") + ">>",
            "<< /Type /Pages /Count 3 /Kids [6 0 R 8 0 R 10 0 R] /MediaBox [0 0 612 792] /Resources << /Font << /F1 3 0 R >> /XObject << /Im1 4 0 R /Im2 5 0 R >> >> >>",
            "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
            Image("FF0000>"),
            Image("0000FF>")
        };
        for (int page = 1; page <= 3; page++) {
            string content = picture(page) + " BT /F1 12 Tf 16 TL 200 " + firstLine + " Td (Body of page " + page + " starts with this line of text) Tj " +
                "T* (and goes on with another line of the same length) Tj T* (before it ends here.) Tj ET";
            objects.Add("<< /Type /Page /Parent 2 0 R /Contents " + (objects.Count + 2) + " 0 R >>");
            objects.Add("<< /Length " + content.Length + " >>\nstream\n" + content + "\nendstream");
        }
        if (figureText is not null) {
            objects.Add("<< /Type /StructTreeRoot /K [13 0 R 14 0 R 15 0 R] >>");
            for (int page = 1; page <= 3; page++) {
                objects.Add("<< /Type /StructElem /S /Figure /P 12 0 R /Pg " + (4 + page * 2) + " 0 R /K 0 /Alt (" + figureText + ") >>");
            }
        }

        var pdf = new StringBuilder("%PDF-1.7\n");
        var offsets = new List<int>();
        for (int index = 0; index < objects.Count; index++) {
            offsets.Add(pdf.Length);
            pdf.Append(index + 1).Append(" 0 obj\n").Append(objects[index]).Append("\nendobj\n");
        }
        int start = pdf.Length;
        pdf.Append("xref\n0 ").Append(objects.Count + 1).Append("\n0000000000 65535 f \n");
        foreach (int offset in offsets) pdf.Append(offset.ToString("D10", System.Globalization.CultureInfo.InvariantCulture)).Append(" 00000 n \n");
        pdf.Append("trailer\n<< /Size ").Append(objects.Count + 1).Append(" /Root 1 0 R >>\nstartxref\n").Append(start).Append("\n%%EOF");
        return Encoding.ASCII.GetBytes(pdf.ToString());

        static string Image(string data) => "<< /Type /XObject /Subtype /Image /Width 1 /Height 1 /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /ASCIIHexDecode /Length " +
            data.Length + " >>\nstream\n" + data + "\nendstream";
    }
}
