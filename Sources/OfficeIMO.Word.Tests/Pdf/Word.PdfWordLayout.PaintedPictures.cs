using System.Text.RegularExpressions;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.Word;
using UglyToad.PdfPig.Core;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

// Pictures of older documents, pictures in text boxes, and drawings of headers, footers and paragraphs that run over pages.
public sealed partial class WordPdfWordLayoutTests {
    // A picture of 20 by 30 points.
    private static string VmlPicture(string position = "", string crop = "", string parent = "pict") =>
        $"<w:{parent}><v:shape xmlns:v=\"urn:schemas-microsoft-com:vml\" type=\"#_x0000_t75\" style=\"{position}width:20pt;height:30pt\"><v:imagedata r:id=\"{{image}}\" {crop}/></v:shape></w:{parent}>";

    private static string PictureFill(string shape, string color) =>
        shape.Replace($"<a:solidFill><a:srgbClr val=\"{color}\"/></a:solidFill>", "<a:blipFill><a:blip r:embed=\"{image}\"/><a:stretch><a:fillRect/></a:stretch></a:blipFill>");

    private static PdfRectangle PictureBox(PdfPigDocument pdf, int page = 1) => Assert.Single(pdf.GetPage(page).GetImages()).BoundingBox;

    // The picture is painted twice as wide as its frame, which hides the half that is cropped.
    [Theory]
    [InlineData("")]
    [InlineData("position:absolute;margin-left:50pt;margin-top:10pt;")]
    public void SaveAsPdf_CropsAnOlderPicture(string position) {
        using PdfPigDocument pdf = Render(Paragraph("TEXT", 240, VmlPicture(position, "cropleft=\"32768f\"")));
        PdfRectangle picture = PictureBox(pdf);
        Assert.Equal(40D, picture.Width, 0.1D);
        Assert.Equal(Margin + (position.Length == 0 ? 0D : 50D) + 20D, picture.Right, 0.1D);
    }

    // The stored picture of an embedded object floats like any other older picture.
    [Theory]
    [InlineData("pict")]
    [InlineData("object")]
    public void SaveAsPdf_PlacesAnOlderPictureOfAHeaderAtItsPosition(string parent) {
        using PdfPigDocument pdf = Render(Paragraph("BODY", 240), Paragraph("HEAD", 240, VmlPicture("position:absolute;margin-left:300pt;margin-top:5pt;", parent: parent)));
        PdfRectangle picture = PictureBox(pdf);
        Assert.Equal(Margin + 300D, picture.Left, 0.1D);
        Assert.Equal(PageHeight - 25D, picture.Top, 0.1D);
    }

    // An exact line is lower than its picture. In the first line of a text box the picture is cut there, and it reaches over the lines above a later one.
    [Theory]
    [InlineData(false, 16D)]
    [InlineData(true, 40D)]
    public void SaveAsPdf_PictureOfATextBoxReachesOverTheLinesAboveIt(bool lines, double height) {
        string content = (lines ? Line(Exact20, null) + Line(Exact20, null) : null) + Line(Exact20, null, InlinePicture(0D));
        using WordDocument document = Load(Paragraph("BODY", 240, AnchoredShape(1, 0, 100D, "FFFFFF", content, "t")));
        OfficeRasterImage page = OfficeRasterImageDecoder.Decode(PdfPageImageRenderer.RenderPageAsPng(
            document.ToPdf(new() { IncludePageNumbers = false }).ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }), 1, 2D));
        int rows = Enumerable.Range(0, page.Height).Count(y => page.GetPixel(2 * 250, y) is { R: > 200, G: < 50 });
        Assert.Equal(height, rows / 2D, 1D);
    }

    // The box stands 200 by 150 points into the page, and its text 7.2 by 3.6 points into the box.
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_PlacesAPictureInATextBoxOfAHeader(bool footer) {
        string story = Paragraph("STORY", 240, AnchoredShape(1, 0, 60D, "FFFFFF", Paragraph("BOX", 240, VmlPicture()), "t"));
        using PdfPigDocument pdf = Render(Paragraph("BODY", 240), footer ? null : story, footer ? story : null);
        PdfRectangle picture = PictureBox(pdf);
        Assert.Equal(207.2D, picture.Left, 0.1D);
        Assert.Equal(PageHeight - 153.6D, picture.Top, 0.1D);
        Assert.Equal(227.2D, Assert.Single(pdf.GetPage(1).GetWords(), word => word.Text == "BOX").BoundingBox.Left, 1D);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_FillsATextBoxOfAHeaderWithItsPicture(bool inBody) {
        string story = Paragraph("STORY", 240, PictureFill(AnchoredShape(1, 0, 60D, "FFFFFF", Paragraph("BOX", 240), "t"), "FFFFFF"));
        using PdfPigDocument pdf = inBody ? Render(story) : Render(Paragraph("BODY", 240), story);
        PdfRectangle picture = PictureBox(pdf);
        Assert.Equal(200D, picture.Left, 0.1D);
        Assert.Equal(200D, picture.Width, 0.1D);
        Assert.Equal(PageHeight - 150D, picture.Top, 0.1D);
        Assert.Equal(60D, picture.Height, 0.1D);
        Assert.Equal(207.2D, Assert.Single(pdf.GetPage(1).GetWords(), word => word.Text == "BOX").BoundingBox.Left, 1D);
    }

    // A box in the line of a footer is as high as it is stored, and its page number stands in it.
    [Fact]
    public void SaveAsPdf_PlacesATextBoxInTheLineOfAFooter() {
        string number = Paragraph(null, 240).Replace("</w:p>", "<w:r><w:t>NUMBER</w:t></w:r><w:fldSimple w:instr=\" PAGE \"><w:r><w:t>9</w:t></w:r></w:fldSimple></w:p>");
        using PdfPigDocument pdf = Render(Paragraph("BODY", 240), footer: Paragraph(null, 240, Inline(0D, Shape(0, 100D, BoxHeight, "<a:noFill/>", "<a:noFill/>", number, "t"))));
        var word = Assert.Single(pdf.GetPage(1).GetWords(), word => word.Text == "NUMBER1");
        Assert.Equal(Margin + 7.2D, word.BoundingBox.Left, 1D);
        Assert.InRange(word.Letters[0].StartBaseLine.Y, 20D + BoxHeight - 3.6D - 14D, 20D + BoxHeight - 3.6D - 7D);
    }

    // The first paragraph of a header keeps the space before it. What it anchors counts from above that space, with a text
    // box beside the picture or without.
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_DrawingOfAHeaderCountsFromAboveTheSpaceOfItsParagraph(bool box) {
        string content = AnchoredPicture(40D, 8D, 200D, 5D, "<wp:wrapNone/>", 0) + (box ? "</w:r><w:r>" + AnchoredShape(2, 0, 60D, "FFFFFF", Paragraph("BOX", 240), "t") : null);
        using PdfPigDocument pdf = Render(Paragraph("BODY", 240), Paragraph("HEAD", 240, content).Replace("w:before=\"0\"", "w:before=\"200\""));
        Assert.Equal(PageHeight - 25D, PictureBox(pdf).Top, 0.1D);
    }

    // The page holds 38 lines of 20 points. A drawing belongs to the page of the line with its anchor, not to the one where the paragraph starts.
    [Theory]
    [InlineData(30, 1)]
    [InlineData(42, 2)]
    public void SaveAsPdf_PaintsADrawingOnThePageOfItsAnchor(int lines, int page) {
        string text = string.Concat(Enumerable.Range(1, 50).Select(line => (line == lines ? $"<w:r>{AnchoredPicture(40D, 8D, 200D, 0D, "<wp:wrapNone/>", 0).Replace("relativeFrom=\"paragraph\"", "relativeFrom=\"page\"")}</w:r>" : null) +
            $"<w:r><w:t>L{line}</w:t></w:r><w:r><w:br/></w:r>"));
        using PdfPigDocument pdf = Render($"<w:p><w:pPr>{Exact20}</w:pPr>{text}</w:p>");
        Assert.Contains(pdf.GetPage(page).GetWords(), word => word.Text == "L" + lines);
        Assert.Equal(page == 1 ? 1 : 0, pdf.GetPage(1).NumberOfImages);
        Assert.Equal(page == 2 ? 1 : 0, pdf.GetPage(2).NumberOfImages);
    }

    // The shadow is a picture of the text, which is found once.
    [Theory]
    [InlineData(0D)]
    [InlineData(4D)]
    public void SaveAsPdf_PaintsTheShadowOfText(double blur) {
        string shadow = $"<w14:shadow xmlns:w14=\"http://schemas.microsoft.com/office/word/2010/wordml\" w14:blurRad=\"{Emus(blur)}\" w14:dist=\"{Emus(6D)}\" w14:dir=\"2700000\" w14:sx=\"100000\" w14:sy=\"100000\" " +
            "w14:kx=\"0\" w14:ky=\"0\" w14:algn=\"tl\"><w14:srgbClr w14:val=\"FF0000\"/></w14:shadow>";
        byte[] Bytes(string effect) => RenderBytes(Paragraph(null, 240, $"<w:rPr>{PlainArial}<w:sz w:val=\"72\"/>{effect}</w:rPr><w:t>IIII</w:t>"));
        (int Count, double Left) Red(byte[] bytes) {
            OfficeRasterImage page = OfficeRasterImageDecoder.Decode(PdfPageImageRenderer.RenderPageAsPng(bytes, 1, 2D));
            var red = Enumerable.Range(0, 200).SelectMany(x => Enumerable.Range(0, 200), (x, y) => (X: x, Color: page.GetPixel(x, y)))
                .Where(pixel => pixel.Color.R > pixel.Color.G + 40 && pixel.Color.R > 150).Select(pixel => pixel.X).ToArray();
            return (red.Length, red.Length == 0 ? 0D : red.Min() / 2D);
        }
        byte[] shadowed = Bytes(shadow);
        Assert.Equal(0, Red(Bytes(string.Empty)).Count);
        Assert.True(Red(shadowed).Count > 50);
        using PdfPigDocument pdf = PdfPigDocument.Open(shadowed);
        Assert.Equal("IIII", Assert.Single(pdf.GetPage(1).GetWords()).Text);
        Assert.InRange(Red(shadowed).Left, Margin + 1D, Margin + 12D);
    }

    // Copies of the letter blur its shadow. None can be fainter than one step of opacity, so a very faint shadow has fewer of them.
    [Theory]
    [InlineData(1)]
    [InlineData(5)]
    [InlineData(102)]
    public void SaveAsPdf_KeepsTheStrengthOfAFaintShadow(int opacity) {
        string shadow = $"<w14:shadow xmlns:w14=\"http://schemas.microsoft.com/office/word/2010/wordml\" w14:blurRad=\"{Emus(4D)}\" w14:dist=\"{Emus(6D)}\" w14:dir=\"2700000\" w14:sx=\"100000\" w14:sy=\"100000\" " +
            $"w14:kx=\"0\" w14:ky=\"0\" w14:algn=\"tl\"><w14:srgbClr w14:val=\"FF0000\"><w14:alpha w14:val=\"{100000 - (int)Math.Round(opacity / 255D * 100000D)}\"/></w14:srgbClr></w14:shadow>";
        byte[] bytes = RenderBytes(Paragraph(null, 240, $"<w:rPr>{PlainArial}<w:sz w:val=\"144\"/>{shadow}</w:rPr><w:t>I</w:t>"));
        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        int copies = pdf.GetPage(1).Paths.Count(path => path.IsFilled);
        double copy = double.Parse(Regex.Match(PdfOperatorSearchText.From(bytes) + Encoding.ASCII.GetString(bytes), @"/ca (0?\.\d+)").Groups[1].Value, System.Globalization.CultureInfo.InvariantCulture);

        Assert.Equal(opacity / 255D, 1D - Math.Pow(1D - copy, copies), 0.03D * Math.Max(0.1D, opacity / 255D));
    }

    // A stroke that runs to a tip thinner than the shadow's precision still casts all of its shadow.
    [Fact]
    public void SaveAsPdf_ShadowKeepsTheThinTipOfALetter() {
        PdfCreateOptions fonts = WordPdfTestFonts.CreateOptions();
        fonts.RegisterNamedFontFamily(new PdfEmbeddedFontFamily("Tip", CreateTipFont()));
        string shadow = $"<w14:shadow xmlns:w14=\"http://schemas.microsoft.com/office/word/2010/wordml\" w14:blurRad=\"0\" w14:dist=\"{Emus(6D)}\" w14:dir=\"2700000\" w14:sx=\"100000\" w14:sy=\"100000\" " +
            "w14:kx=\"0\" w14:ky=\"0\" w14:algn=\"tl\"><w14:srgbClr w14:val=\"FF0000\"/></w14:shadow>";
        using WordDocument document = Load(Paragraph(null, 240, $"<w:rPr><w:rFonts w:ascii=\"Tip\" w:hAnsi=\"Tip\"/><w:sz w:val=\"144\"/>{shadow}</w:rPr><w:t>I</w:t>"));
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false, PdfOptions = fonts })
            .ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));

        // The tip reaches 1500 of the 2048 units of the em.
        Assert.Equal(72D * 1500D / 2048D, Assert.Single(pdf.GetPage(1).Paths, path => path.IsFilled).GetBoundingRectangle()!.Value.Width, 0.5D);
    }

    /// <summary>A font whose letters all stand upright, one unit wide, with a tip that runs along the baseline.</summary>
    private static byte[] CreateTipFont() {
        byte[] font = OfficeIMO.TestAssets.ManagedTextShapingTestAssets.CreateFontWithLayoutMetrics(2048, 1854, -434, 1854, 434, new Dictionary<int, ushort> { [' '] = 569, ['I'] = 1600 });
        var glyph = new List<byte>();
        void Add(params int[] values) { foreach (int value in values) { glyph.Add((byte)(value >> 8)); glyph.Add((byte)value); } }
        // One contour of five points on the outline: its box, the last point, no instructions, the flags, and the steps between the points.
        Add(1, 0, 0, 1500, 1000, 4, 0);
        glyph.AddRange(new byte[] { 1, 1, 1, 1, 1 });
        Add(0, 1500, -1497, 0, -3, 0, 3, -3, 1000, 0);
        while (glyph.Count % 4 != 0) glyph.Add(0);
        var tables = new SortedDictionary<string, byte[]>(StringComparer.Ordinal);
        int Read(int offset) => font[offset] << 24 | font[offset + 1] << 16 | font[offset + 2] << 8 | font[offset + 3];
        for (int record = 12; record < 12 + font[5] * 16; record += 16)
            tables[Encoding.ASCII.GetString(font, record, 4)] = font.AsSpan(Read(record + 8), Read(record + 12)).ToArray();
        int glyphs = tables["maxp"][4] << 8 | tables["maxp"][5];
        bool wide = tables["head"][51] == 1;
        tables["glyf"] = Enumerable.Repeat(glyph, glyphs).SelectMany(static bytes => bytes).ToArray();
        tables["loca"] = Enumerable.Range(0, glyphs + 1).Select(index => index * glyph.Count).SelectMany(offset => wide
            ? new[] { (byte)(offset >> 24), (byte)(offset >> 16), (byte)(offset >> 8), (byte)offset } : new[] { (byte)(offset >> 9), (byte)(offset >> 1) }).ToArray();
        return OfficeTrueTypeFont.WriteFontFile(tables);
    }

    // The width and spacing of shadowed text do not reach the text before it.
    [Theory]
    [InlineData("<w:w w:val=\"200\"/>")]
    [InlineData("<w:spacing w:val=\"100\"/>")]
    public void SaveAsPdf_ShadowLeavesTheSpacingOfTheTextBeforeIt(string spacing) {
        const string shadow = "<w14:shadow xmlns:w14=\"http://schemas.microsoft.com/office/word/2010/wordml\" w14:blurRad=\"50800\" w14:dist=\"38100\" w14:dir=\"2700000\" w14:sx=\"100000\" w14:sy=\"100000\" " +
            "w14:kx=\"0\" w14:ky=\"0\" w14:algn=\"tl\"><w14:srgbClr w14:val=\"FF0000\"/></w14:shadow>";
        double Width(string effect) {
            using PdfPigDocument pdf = Render("<w:p><w:r><w:t xml:space=\"preserve\">PLAIN </w:t></w:r><w:r><w:rPr>" + spacing + effect + "</w:rPr><w:t>WIDE</w:t></w:r></w:p>");
            return pdf.GetPage(1).GetWords().Single(word => word.Text == "PLAIN").BoundingBox.Width;
        }
        Assert.Equal(Width(string.Empty), Width(shadow), 0.05D);
    }

    // Text beside other text of the same font in a table cell has its own shadow or none.
    [Fact]
    public void SaveAsPdf_ShadowInATableCellStaysWithItsRun() {
        string shadow = $"<w14:shadow xmlns:w14=\"http://schemas.microsoft.com/office/word/2010/wordml\" w14:blurRad=\"0\" w14:dist=\"{Emus(6D)}\" w14:dir=\"2700000\" w14:sx=\"100000\" w14:sy=\"100000\" " +
            "w14:kx=\"0\" w14:ky=\"0\" w14:algn=\"tl\"><w14:srgbClr w14:val=\"FF0000\"/></w14:shadow>";
        string Run(string effect) => $"<w:r><w:rPr>{PlainArial}<w:sz w:val=\"72\"/>{effect}</w:rPr><w:t>IIII</w:t></w:r>";
        int ShadowWidth(string runs) {
            OfficeRasterImage page = OfficeRasterImageDecoder.Decode(PdfPageImageRenderer.RenderPageAsPng(RenderBytes(Table(300D, Row(Cell(300D, "<w:p>" + runs + "</w:p>")))), 1, 1D));
            int[] red = Enumerable.Range(0, page.Width).Where(x => Enumerable.Range(0, 200).Any(y => page.GetPixel(x, y) is var color && color.R > color.G + 40 && color.R > 150)).ToArray();
            return red.Max() - red.Min();
        }
        int expected = ShadowWidth(Run(shadow));
        Assert.InRange(ShadowWidth(Run(shadow) + Run(string.Empty)), expected - 1, expected + 1);
        Assert.InRange(ShadowWidth(Run(string.Empty) + Run(shadow)), expected - 1, expected + 1);
    }

    // A horizontal line that is a picture stands where its own alignment puts it, whatever that of the paragraph.
    [Theory]
    [InlineData("center", 0.5D)]
    [InlineData("right", 1D)]
    [InlineData("left", 0D)]
    public void SaveAsPdf_PictureLineTakesItsOwnAlignment(string align, double share) {
        string line = VmlPicture().Replace(" type=", $" xmlns:o=\"urn:schemas-microsoft-com:office:office\" o:hr=\"t\" o:hralign=\"{align}\" type=");
        using PdfPigDocument pdf = Render($"<w:p><w:pPr><w:jc w:val=\"{(align == "left" ? "right" : "left")}\"/></w:pPr><w:r>{line}</w:r></w:p>");
        Assert.Equal(Margin + share * (pdf.GetPage(1).Width - 2D * Margin - 20D), PictureBox(pdf).Left, 0.2D);
    }

    [Fact]
    public void SaveAsPdf_HiddenPictureLineLeavesTheTextWhereItIs() {
        string line = VmlPicture().Replace(" type=", " xmlns:o=\"urn:schemas-microsoft-com:office:office\" o:hr=\"t\" o:hralign=\"right\" type=");
        using PdfPigDocument pdf = Render($"<w:p><w:r><w:t>LEFT</w:t></w:r><w:r><w:rPr><w:vanish/></w:rPr>{line}</w:r></w:p>");
        Assert.Equal(Margin, Assert.Single(pdf.GetPage(1).GetWords()).BoundingBox.Left, 2D);
    }
}
