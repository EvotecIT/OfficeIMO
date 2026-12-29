using System.Globalization;
using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

// Pictures and objects of the documents: inline, or anchored to a paragraph.
public sealed partial class WordPdfWordLayoutTests {
    private const double BoxHeight = 40D;

    // A drawing that counts from its paragraph starts above the border over the text.
    [Fact]
    public void SaveAsPdf_PictureCountsFromAboveTheTopBorderOfItsParagraph() {
        string picture = AnchoredPicture(40D, 40D, 200D, 0D, "<wp:wrapNone/>", 0);
        string Bordered(string borders) => Paragraph("TEXT", 240, picture).Replace("<w:pPr>", "<w:pPr>" + borders);
        using PdfPigDocument plain = Render(Bordered(""));
        using PdfPigDocument pdf = Render(Bordered("<w:pBdr><w:top w:val=\"single\" w:sz=\"24\" w:space=\"5\"/></w:pBdr>"));
        static double Top(PdfPigDocument document) => Assert.Single(document.GetPage(1).GetImages()).BoundingBox.Top;
        Assert.Equal(8D, Baseline(plain, "TEXT") - Baseline(pdf, "TEXT"), 0.1D);
        Assert.Equal(Top(plain), Top(pdf), 0.1D);
    }

    // The space before a paragraph is dropped where a page begins inside a section, and kept by the first paragraph of a section
    // and, before Word 2013, by one that starts its page. A drawing counts from the top of the page in every case.
    [Theory]
    [InlineData(WordCompatibilityMode.Word2010, false)]
    [InlineData(WordCompatibilityMode.Word2013, false)]
    [InlineData(WordCompatibilityMode.Word2010, true)]
    [InlineData(WordCompatibilityMode.Word2013, true)]
    public void SaveAsPdf_DrawingCountsFromTheTopOfThePageItsParagraphStarts(WordCompatibilityMode mode, bool wraps) {
        const string Break = "<w:pageBreakBefore/>", Border = "<w:pBdr><w:top w:val=\"single\" w:sz=\"8\" w:space=\"0\" w:color=\"0000FF\"/></w:pBdr>";
        const string Section = "<w:p><w:pPr><w:sectPr><w:type w:val=\"nextPage\"/></w:sectPr></w:pPr></w:p>";
        string picture = AnchoredPicture(40D, 8D, 200D, 0D, wraps ? "<wp:wrapSquare wrapText=\"bothSides\"/>" : "<wp:wrapNone/>", 0);
        foreach (string properties in new[] { "", Border, Break, Break + Border }) {
            string target = Paragraph("TEXT", 240, picture).Replace("<w:pPr>", "<w:pPr>" + properties).Replace("w:before=\"0\"", "w:before=\"480\"");
            string before = properties.StartsWith(Break, StringComparison.Ordinal) ? Exact("FIRST", 20D) : Exact("FIRST", 20D) + Section;
            using PdfPigDocument pdf = RenderIn(mode, before + target);
            var page = pdf.GetPage(2);
            Assert.Contains(page.GetWords(), word => word.Text == "TEXT");
            Assert.Equal(page.Height - 36D, Assert.Single(page.GetImages()).BoundingBox.Top, 0.1D);
        }
    }

    // The text of the paragraph that starts the page moves below the wide float there. What the paragraph anchors still counts
    // from the top of the page, and the text keeps clear of the place where the picture is painted.
    [Theory]
    [InlineData(WordCompatibilityMode.Word2010)]
    [InlineData(WordCompatibilityMode.Word2013)]
    public void SaveAsPdf_DrawingCountsFromTheTopOfThePageWhenAFloatMovesItsText(WordCompatibilityMode mode) {
        const string Properties = "<w:pageBreakBefore/><w:pBdr><w:top w:val=\"single\" w:sz=\"8\" w:space=\"10\" w:color=\"0000FF\"/></w:pBdr>";
        const string Square = "<wp:wrapSquare wrapText=\"bothSides\"/>";
        string wide = AnchoredPicture(523D, 30D, 0D, 0D, Square, 0).Replace("relativeFrom=\"paragraph\"", "relativeFrom=\"margin\"");
        foreach (string wrap in new[] { "<wp:wrapNone/>", Square }) {
            string shape = AnchoredShape("rect", 20D, 8D).Replace("relativeFrom=\"page\"><wp:posOffset>" + Emus(150D), "relativeFrom=\"paragraph\"><wp:posOffset>0").Replace("<wp:wrapNone/>", wrap);
            string target = Paragraph("TEXT", 240, wide + "</w:r><w:r>" + AnchoredPicture(40D, 8D, 200D, 0D, wrap, 0) + "</w:r><w:r>" + shape).Replace("<w:pPr>", "<w:pPr>" + Properties);
            using PdfPigDocument pdf = RenderIn(mode, Exact("FIRST", 20D) + target);
            var page = pdf.GetPage(2);
            double top = page.Height - 36D;
            Assert.True(page.GetWords().Single(word => word.Text == "TEXT").BoundingBox.Top < top - 30D);
            Assert.All(page.GetImages(), image => Assert.Equal(top, image.BoundingBox.Top, 0.1D));
            Assert.Equal(2, page.GetImages().Count());
            Assert.Equal(top, Assert.Single(page.Paths, path => path.IsStroked && path.StrokeColor.ToRGBValues() == (1D, 0D, 0D)).GetBoundingRectangle()!.Value.Top, 0.1D);
        }
    }

    private static string Emus(double points) => ((long)(points * 12700D)).ToString(CultureInfo.InvariantCulture);

    private static string Inline(double extent, string graphic, double width = 100D, double height = BoxHeight) =>
        $"<w:drawing><wp:inline distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\"><wp:extent cx=\"{Emus(width)}\" cy=\"{Emus(height)}\"/>" +
        $"<wp:effectExtent l=\"{Emus(extent)}\" t=\"{Emus(extent)}\" r=\"{Emus(extent)}\" b=\"{Emus(extent)}\"/><wp:docPr id=\"1\" name=\"Object\"/>{graphic}</wp:inline></w:drawing>";

    private static string InlinePicture(double extent) =>
        Inline(extent, "<a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/picture\"><pic:pic><pic:nvPicPr><pic:cNvPr id=\"1\" name=\"Picture\"/><pic:cNvPicPr/></pic:nvPicPr>" +
            "<pic:blipFill><a:blip r:embed=\"{image}\"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/>" +
            $"<a:ext cx=\"{Emus(100D)}\" cy=\"{Emus(BoxHeight)}\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic>");

    private static string AnchoredPicture(double width, double height, double x, double y, string wrap, int behind, string horizontal = "margin") =>
        InlinePicture(0D)
            .Replace("<wp:inline distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\">",
                $"<wp:anchor distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\" simplePos=\"0\" relativeHeight=\"1\" behindDoc=\"{behind}\" locked=\"0\" layoutInCell=\"1\" allowOverlap=\"1\"><wp:simplePos x=\"0\" y=\"0\"/>" +
                $"<wp:positionH relativeFrom=\"{horizontal}\"><wp:posOffset>{Emus(x)}</wp:posOffset></wp:positionH><wp:positionV relativeFrom=\"paragraph\"><wp:posOffset>{Emus(y)}</wp:posOffset></wp:positionV>")
            .Replace("</wp:inline>", "</wp:anchor>").Replace("<wp:docPr", wrap + "<wp:docPr")
            .Replace($"cx=\"{Emus(100D)}\" cy=\"{Emus(BoxHeight)}\"", $"cx=\"{Emus(width)}\" cy=\"{Emus(height)}\"");

    // Word underlines an inserted picture, so its line keeps the paragraph font's room below the picture.
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_InsertedPictureKeepsTheDescentOfItsLine(bool header) {
        string Story(bool inserted) => "<w:p><w:pPr><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"240\" w:lineRule=\"auto\"/></w:pPr>" +
            (inserted ? "<w:ins w:id=\"1\" w:author=\"A\">" : null) + "<w:r>" + InlinePicture(0D) + "</w:r>" + (inserted ? "</w:ins>" : null) + "</w:p>";
        double Next(bool inserted, WordPdfMarkupView view) {
            string next = Paragraph("NEXT", 240);
            using WordDocument document = header ? Load(Paragraph("BODY", 240), Story(inserted) + next) : Load(Story(inserted) + next);
            using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false, Markup = view })
                .ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
            return Baseline(pdf, "NEXT");
        }
        double plain = Next(false, WordPdfMarkupView.Inline);
        Assert.InRange(plain - Next(true, WordPdfMarkupView.Inline), 2D, 4D);
        Assert.Equal(plain, Next(true, WordPdfMarkupView.Final), 2);
    }

    // The picture takes 500 of the line's 523.3 points; the default stops are 36 points apart, so the next is at 504.
    [Theory]
    [InlineData(500D, 1)]
    [InlineData(510D, 2)]
    public void SaveAsPdf_TabWithoutRoomAfterAPictureTakesTheNextLine(double width, int lines) {
        string Body(string? tab) => Paragraph("TOP", 240) + Paragraph(null, 240, InlinePicture(0D).Replace($"cx=\"{Emus(100D)}\"", $"cx=\"{Emus(width)}\"") + tab) + Paragraph("NEXT", 240);
        using PdfPigDocument with = Render(Body("<w:tab/>"));
        using PdfPigDocument without = Render(Body(null));
        double added = Baseline(without, "NEXT") - Baseline(with, "NEXT");
        if (lines == 1) Assert.Equal(0D, added, 2);
        else Assert.InRange(added, 11D, 16D);
    }

    // A picture fills a shape without text as it fills the box of a picture; here it ends a quarter before the right edge.
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void SaveAsPdf_PictureFillsAShape(bool floating) {
        const string shape = "<a:graphic><a:graphicData uri=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\"><wps:wsp><wps:cNvSpPr/><wps:spPr>" +
            "<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom><a:blipFill><a:blip r:embed=\"{image}\"/><a:stretch><a:fillRect r=\"25000\"/></a:stretch></a:blipFill><a:ln><a:noFill/></a:ln></wps:spPr>" +
            "<wps:bodyPr/></wps:wsp></a:graphicData></a:graphic>";
        string drawing = Inline(0D, shape);
        if (floating) drawing = drawing.Replace("<wp:inline ", "<wp:anchor simplePos=\"0\" relativeHeight=\"1\" behindDoc=\"0\" locked=\"0\" layoutInCell=\"1\" allowOverlap=\"1\" ").Replace("</wp:inline>", "</wp:anchor>")
            .Replace("<wp:extent", "<wp:simplePos x=\"0\" y=\"0\"/><wp:positionH relativeFrom=\"margin\"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom=\"margin\"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent")
            .Replace("<wp:docPr", "<wp:wrapNone/><wp:docPr");
        using PdfPigDocument pdf = Render(Paragraph("TEXT", 240) + Paragraph(null, 240, drawing));
        var picture = Assert.Single(pdf.GetPage(1).GetImages()).BoundingBox;
        Assert.Equal(75D, picture.Width, 0.1D);
        Assert.Equal(BoxHeight, picture.Height, 0.1D);
        Assert.Equal(Margin, picture.Left, 0.1D);

        // In a group, the text of the shape stands on its picture.
        string filled = shape.Substring(shape.IndexOf("<wps:wsp>", StringComparison.Ordinal)).Replace("</a:graphicData></a:graphic>", string.Empty);
        string extent = $"cx=\"{Emus(100D)}\" cy=\"{Emus(BoxHeight)}\"";
        string group = drawing.Replace(filled, "<wpg:wgp xmlns:wpg=\"http://schemas.microsoft.com/office/word/2010/wordprocessingGroup\"><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm><a:off x=\"0\" y=\"0\"/>" +
            $"<a:ext {extent}/><a:chOff x=\"0\" y=\"0\"/><a:chExt {extent}/></a:xfrm></wpg:grpSpPr>" +
            filled.Replace("<wps:spPr>", $"<wps:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext {extent}/></a:xfrm>").Replace("<wps:bodyPr/>", "<wps:txbx><w:txbxContent>" + Paragraph("INGROUP", 240) + "</w:txbxContent></wps:txbx><wps:bodyPr/>") +
            "</wpg:wgp>").Replace("2010/wordprocessingShape\"><wpg:", "2010/wordprocessingGroup\"><wpg:");
        using (PdfPigDocument grouped = Render(Paragraph("TEXT", 240) + Paragraph(null, 240, group))) {
            Assert.Equal(75D, Assert.Single(grouped.GetPage(1).GetImages()).BoundingBox.Width, 0.1D);
            Assert.Single(grouped.GetPage(1).GetWords(), word => word.Text == "INGROUP");
        }

        // A picture that fills a shape counts against the paragraph's limit like any other.
        using WordDocument two = Load(Paragraph("TEXT", 240) + Paragraph(null, 240, drawing + drawing));
        Assert.Throws<OfficeLimitExceededException>(() => two.ToPdf(new WordPdfExportOptions { MaxImagesPerParagraph = 1 }));
        Assert.Null(Record.Exception(() => two.ToPdf(new WordPdfExportOptions { MaxImagesPerParagraph = 2 })));
    }

    // The picture that fills a text box counts together with the other pictures of the paragraph.
    [Theory]
    [InlineData(false, false)]
    [InlineData(true, false)]
    [InlineData(false, true)]
    public void SaveAsPdf_PictureOfATextBoxSharesTheImageLimitOfItsParagraph(bool inline, bool cell) {
        string box = PictureFill(AnchoredShape(1, 0, 60D, "FFFFFF", Paragraph("BOX", 240), "t"), "FFFFFF");
        string story = Paragraph("STORY", 240, box + (inline ? InlinePicture(0D) : cell ? box : AnchoredPicture(40D, 40D, 0D, 0D, "<wp:wrapNone/>", 0, "column")));
        using WordDocument document = Load(cell ? Table(300D, Row(Cell(300D, story))) + Paragraph("END", 240) : story);

        Assert.Throws<OfficeLimitExceededException>(() => document.ToPdf(new WordPdfExportOptions { MaxImagesPerParagraph = 1 }));
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { MaxImagesPerParagraph = 2 })
            .ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        Assert.Equal(2, pdf.GetPage(1).GetImages().Count());
    }
}
