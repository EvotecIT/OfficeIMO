using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using UglyToad.PdfPig.Content;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

// Pictures, headings and frames where lines, columns and page parts meet.
public sealed partial class WordPdfWordLayoutTests {
    private static string SizedPicture(double width, double height) =>
        InlinePicture(0D).Replace($"cx=\"{Emus(100D)}\" cy=\"{Emus(BoxHeight)}\"", $"cx=\"{Emus(width)}\" cy=\"{Emus(height)}\"");

    // A line of pictures has the height of its picture's font since Word 2013, and that of the break that ends it before.
    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public void SaveAsPdf_BrokenPictureLineTakesTheFontWordUsesForIt(bool legacy, bool cell) {
        (double Height, double Picture) Measure(int first, int lineBreak, int second) {
            string Run(int size, string content) => $"<w:r><w:rPr><w:sz w:val=\"{size}\"/></w:rPr>{content}</w:r>";
            string picture = SizedPicture(20D, 2D), start = first == lineBreak ? Run(first, picture + "<w:br/>") : Run(first, picture) + Run(lineBreak, "<w:br/>");
            string lines = Paragraph(null, 240).Replace("</w:p>", start + Run(second, picture) + "</w:p>");
            using PdfPigDocument pdf = RenderIn(legacy ? WordCompatibilityMode.Word2010 : WordCompatibilityMode.Word2013, Paragraph("TOP", 240) +
                (cell ? Table(200D, Row(Cell(200D, lines))) : lines) + Paragraph("END", 240));
            return (Baseline(pdf, "TOP") - Baseline(pdf, "END"), Baseline(pdf, "TOP") - pdf.GetPage(1).GetImages().Max(image => image.BoundingBox.Bottom));
        }
        (double small, double top) = Measure(22, 22, 22);
        foreach ((int first, int lineBreak, int second) in new[] { (144, 144, 22), (144, 22, 22), (22, 22, 144), (22, 144, 144), (22, 144, 22), (144, 144, 144) }) {
            (double height, double picture) = Measure(first, lineBreak, second);
            bool tallFirst = (legacy ? lineBreak : first) == 144, tallSecond = !legacy && second == 144;
            int tall = (tallFirst ? 1 : 0) + (tallSecond ? 1 : 0);
            Assert.InRange(height - small, tall * 65D - 0.2D, tall * 85D + 0.2D);
            Assert.InRange(picture - top, tallFirst ? 65D : -0.2D, tallFirst ? 85D : 0.2D);
        }
    }

    // The tab stops of a heading keep their place where the heading goes on beside a picture on the next page.
    [Fact]
    public void SaveAsPdf_ContinuedHeadingKeepsItsTabStops() {
        double Stop(double above, int page) {
            string picture = "<w:r>" + AnchoredPicture(80D, 40D, 440D, 0D, "<wp:wrapSquare wrapText=\"bothSides\"/>", 0) + "</w:r>";
            string heading = "<w:p><w:pPr><w:tabs><w:tab w:val=\"left\" w:pos=\"3900\"/></w:tabs><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"400\" w:lineRule=\"exact\"/>" +
                "<w:ind w:left=\"800\" w:hanging=\"800\"/><w:outlineLvl w:val=\"0\"/></w:pPr>" + picture + "<w:r><w:t>H1</w:t>" +
                string.Concat(Enumerable.Range(2, 5).Select(line => $"<w:br/><w:t>H{line}</w:t>")) + "<w:tab/><w:t>TABBED</w:t></w:r></w:p>";
            using PdfPigDocument pdf = Render(Exact("TOP", above) + heading);
            return Left(pdf.GetPage(page), "TABBED");
        }
        Assert.Equal(Stop(20D, 1), Stop(700D, 2), 0.2D);
    }

    // Text on one side of an object keeps its height when only a picture stands on the other side.
    [Fact]
    public void SaveAsPdf_PictureBesideAnObjectKeepsTheHeightOfTheTextOnItsRow() {
        double Next(double pictureHeight) {
            string floating = "<w:r>" + AnchoredPicture(100D, 160D, 200D, 0D, "<wp:wrapSquare wrapText=\"bothSides\"/>", 0) + "</w:r>";
            string text = "<w:r><w:rPr><w:sz w:val=\"100\"/></w:rPr><w:t xml:space=\"preserve\">MMM </w:t></w:r><w:r>" + SizedPicture(215D, pictureHeight) + "</w:r><w:r><w:t>NEXTROWS</w:t></w:r>";
            using PdfPigDocument pdf = RenderIn(WordCompatibilityMode.Word2013, Paragraph(null, 240).Replace("</w:p>", floating + text + "</w:p>"));
            Page page = pdf.GetPage(1);
            return Below(page, "NEXTROWS") - Below(page, "MMM");
        }
        Assert.InRange(Next(10D), 14D, 60D);
    }

    // The text of a group in a line of a header belongs to the header, which is no content of a tagged document.
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_GroupTextInAHeaderLineStaysOutOfTheDocumentStructure(bool footer) {
        int Elements(string text) {
            string story = Paragraph("RUNNING", 240, InlineGroup(100D, text));
            using WordDocument document = Load(Paragraph("BODY", 240), footer ? null : story, footer ? story : null);
            byte[] bytes = document.ToPdf(new WordPdfExportOptions {
                IncludePageNumbers = false, PdfOptions = new PdfCreateOptions { TaggedStructureMode = PdfTaggedStructureMode.CatalogMarkers }
            }).ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });
            using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
            Assert.Equal(text.Length > 0, pdf.GetPage(1).GetWords().Any(word => word.Text.StartsWith("BOXED", StringComparison.Ordinal)));
            return System.Text.RegularExpressions.Regex.Matches(System.Text.Encoding.ASCII.GetString(bytes), "/Type\\s*/StructElem").Count;
        }
        Assert.Equal(Elements(string.Empty), Elements("<w:r><w:t>BOXED</w:t></w:r>"));
    }

    // A canvas in a section of several columns shows its words once.
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_CanvasTextInColumnsIsDrawnOnce(bool columns) {
        string canvas = InlineGroup(100D, "<w:r><w:t>BOXED</w:t></w:r>")
            .Replace("http://schemas.microsoft.com/office/word/2010/wordprocessingGroup\"><wpg:wgp", "http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas\"><wpg:wgp");
        int start = canvas.IndexOf("<wpg:wgp", StringComparison.Ordinal), shape = canvas.IndexOf("<wps:wsp>", StringComparison.Ordinal), end = canvas.IndexOf("</wpg:wgp>", StringComparison.Ordinal);
        canvas = canvas.Substring(0, start) + "<wpc:wpc xmlns:wpc=\"http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas\"><wpc:bg/><wpc:whole/>" +
            canvas.Substring(shape, end - shape) + "</wpc:wpc>" + canvas.Substring(end + "</wpg:wgp>".Length);
        string content = Paragraph("WORDS", 240, canvas);
        using PdfPigDocument pdf = Render(columns ? ColumnSection(content, "<w:cols w:num=\"2\" w:space=\"400\"/>") : content);
        Assert.Single(pdf.GetPages().SelectMany(page => page.GetWords()), word => word.Text.Contains("BOXED"));
    }

    // A floating right-to-left table keeps its side also in columns, where it stands in the text.
    [Theory]
    [InlineData("right", true)]
    [InlineData("left", false)]
    public void SaveAsPdf_FloatingRightToLeftTableKeepsItsSideInColumns(string side, bool right) {
        string table = Table(100D, Row(Cell(100D, Exact("CELL", 20D))), $"<w:tblpPr w:vertAnchor=\"text\" w:horzAnchor=\"margin\" w:tblpXSpec=\"{side}\" w:tblpY=\"1\"/>")
            .Replace("<w:tblW", "<w:bidiVisual/><w:tblW");
        using PdfPigDocument pdf = Render(ColumnSection(Exact("TOP", 20D) + table, "<w:cols w:num=\"2\" w:space=\"400\"/>"));
        // The column is 251.6 points wide.
        Assert.Equal(right, pdf.GetPage(1).Letters.First(letter => letter.Value == "C").StartBaseLine.X > 36D + 100D);
    }
}
