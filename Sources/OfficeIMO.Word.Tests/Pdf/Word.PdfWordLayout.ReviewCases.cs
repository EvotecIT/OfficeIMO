using System.Globalization;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using UglyToad.PdfPig.Core;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

// Content that stands where two layout rules meet.
public sealed partial class WordPdfWordLayoutTests {
    // The section break starts the page the bookmark after the page break belongs to.
    [Fact]
    public void SaveAsPdf_BookmarkBehindTheLastPageBreakOfASectionPointsToTheNextSection() {
        byte[] bytes = RenderBytes(
            "<w:p><w:pPr><w:sectPr><w:pgSz w:w=\"12240\" w:h=\"15840\"/></w:sectPr></w:pPr><w:r><w:t>FIRST</w:t></w:r>" +
            "<w:r><w:br w:type=\"page\"/></w:r><w:bookmarkStart w:id=\"1\" w:name=\"Target\"/><w:bookmarkEnd w:id=\"1\"/></w:p>" +
            Paragraph("NEXT", 240) + "<w:p><w:hyperlink w:anchor=\"Target\"><w:r><w:t>LINK</w:t></w:r></w:hyperlink></w:p>");
        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        Assert.Equal(2, pdf.NumberOfPages);
        Assert.Equal(2, Assert.Single(PdfDocument.Load(bytes).Inspect().NamedDestinations, target => target.Name == "Target").PageNumber);
    }

    // Word for Windows hangs the balloon from the end of the comment's text only.
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_BalloonOfACommentOverTwoPagesIsDrawnOnce(bool cell) {
        using WordDocument document = WordDocument.Create();
        WordParagraph holder = cell ? document.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0] : document.AddParagraph();
        holder.AddText(string.Join(" ", Enumerable.Repeat("reviewed", 900))).AddComment("Check", "Anna Smith", "AS");
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { WordEdition = WordPdfWordEdition.WordForWindows })
            .ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        Assert.True(pdf.NumberOfPages > 1);
        int[] pages = pdf.GetPages().Where(page => page.GetWords().Any(word => word.Text == "[AS1]:")).Select(page => page.Number).ToArray();
        Assert.Equal(new[] { pdf.NumberOfPages }, pages);
    }

    [Fact]
    public void SaveAsPdf_FloatingTextBoxAloneInACellIsDrawnOnce() {
        const string cell = "<w:tc><w:tcPr><w:tcW w:w=\"8000\" w:type=\"dxa\"/></w:tcPr><w:p><w:r>";
        using PdfPigDocument pdf = Render("<w:tbl><w:tblPr><w:tblW w:w=\"8000\" w:type=\"dxa\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"8000\"/></w:tblGrid><w:tr>" +
            cell + AnchoredShape(5, 0, 40D, "FFFF00", Paragraph("BOXED", 240), "t") + "</w:r></w:p></w:tc></w:tr></w:tbl>" + Paragraph("AFTER", 240));
        Assert.Single(pdf.GetPage(1).GetWords(), word => word.Text == "BOXED");
    }

    private static string InlineGroup(double width) {
        string shape = $"<wps:wsp><wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"{Emus(width)}\" cy=\"{Emus(BoxHeight)}\"/></a:xfrm>" +
            "<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val=\"00FF00\"/></a:solidFill></wps:spPr><wps:bodyPr/></wps:wsp>";
        return Inline(0D, "<a:graphic><a:graphicData uri=\"http://schemas.microsoft.com/office/word/2010/wordprocessingGroup\"><wpg:wgp xmlns:wpg=\"http://schemas.microsoft.com/office/word/2010/wordprocessingGroup\"><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm>" +
            $"<a:off x=\"0\" y=\"0\"/><a:ext cx=\"{Emus(width)}\" cy=\"{Emus(BoxHeight)}\"/><a:chOff x=\"0\" y=\"0\"/><a:chExt cx=\"{Emus(width)}\" cy=\"{Emus(BoxHeight)}\"/></a:xfrm></wpg:grpSpPr>" +
            shape + "</wpg:wgp></a:graphicData></a:graphic>", width);
    }

    // A footer keeps the layout of its paragraphs when one of them holds a group in line.
    [Fact]
    public void SaveAsPdf_FooterDrawsAnInlineGroupAndKeepsItsIndents() {
        string text = Paragraph("FOOT", 240).Replace("</w:pPr>", "<w:ind w:left=\"800\"/></w:pPr>");
        using PdfPigDocument pdf = Render(Paragraph("BODY", 240), footer: "<w:p><w:r>" + InlineGroup(100D) + "</w:r></w:p>" + text);
        Assert.Contains(pdf.GetPage(1).Paths, path => path.IsFilled && path.FillColor?.ToRGBValues() == (0D, 1D, 0D));
        Assert.Equal(76D, pdf.GetPage(1).GetWords().Single(word => word.Text == "FOOT").Letters[0].StartBaseLine.X, 0.1D);
    }

    // A distance from the margins counts from where a tall header or footer lets the body start and end, in every story.
    [Theory]
    [InlineData("header", "margin", null, 0D)]
    [InlineData("body", "margin", null, 0D)]
    [InlineData("header", "margin", "center", .5D)]
    [InlineData("header", "margin", "bottom", 1D)]
    [InlineData("header", "bottomMargin", "top", 1D)]
    [InlineData("header", "margin", null, 0D, true)]
    public void SaveAsPdf_DrawingFollowsTheMarginsThatATallHeaderLeaves(string story, string reference, string? alignment, double fromFooter, bool wraps = false) {
        (double Shape, double Body) Place(int headerLines, int footerLines) {
            string shape = AnchoredShape("rect", 20D, 20D).Replace($"<wp:positionV relativeFrom=\"page\"><wp:posOffset>{Emus(150D)}</wp:posOffset>",
                $"<wp:positionV relativeFrom=\"{reference}\">" + (alignment == null ? $"<wp:posOffset>{Emus(20D)}</wp:posOffset>" : $"<wp:align>{alignment}</wp:align>"));
            if (wraps) shape = shape.Replace("<wp:wrapNone/>", "<wp:wrapSquare wrapText=\"bothSides\"/>");
            string Lines(string text, int count) => string.Concat(Enumerable.Range(0, count).Select(line => Paragraph(text, 240)));
            using PdfPigDocument pdf = Render(Paragraph("BODY", 240, story == "body" ? shape : null),
                Paragraph("HEAD", 240, story == "header" ? shape : null) + Lines("HEAD", headerLines), Lines("FOOT", footerLines));
            return (RedPath(pdf).GetBoundingRectangle()!.Value.Top, Baseline(pdf, "BODY"));
        }
        // The footer grows by the same lines as the header, so both move the body by the same distance.
        (double shortTop, double shortBody) = Place(8, 9);
        (double topShape, double topBody) = Place(12, 9);
        double lines = shortBody - topBody;
        Assert.True(lines > 40D);
        Assert.Equal(lines * (1D - fromFooter), shortTop - topShape, 0.15D);
        Assert.Equal(lines * fromFooter, Place(8, 13).Shape - shortTop, 0.15D);
    }

    // Word draws a horizontal line across the text whatever width the file gives, near the end of the line of text it takes,
    // also when the line is a tracked insertion.
    [Theory]
    [InlineData("0", 3D, false)]
    [InlineData("200pt", 1.5D, false)]
    [InlineData("200pt", 1.5D, true)]
    public void SaveAsPdf_HorizontalLineReachesAcrossTheText(string width, double height, bool inserted) {
        string line = "<w:pict><v:rect xmlns:v=\"urn:schemas-microsoft-com:vml\" xmlns:o=\"urn:schemas-microsoft-com:office:office\" " +
            $"style=\"width:{width};height:{height.ToString(CultureInfo.InvariantCulture)}pt\" o:hralign=\"center\" o:hr=\"t\" fillcolor=\"red\" stroked=\"f\"/></w:pict>";
        string paragraph = Paragraph(null, 240, line);
        if (inserted) paragraph = paragraph.Replace("<w:r>", "<w:ins w:id=\"8\" w:author=\"A\"><w:r>").Replace("</w:r>", "</w:r></w:ins>");
        using PdfPigDocument pdf = Render(Exact("TOP", 20D) + paragraph + Exact("NEXT", 20D));
        using PdfPigDocument plain = Render(Exact("TOP", 20D) + Paragraph(null, 240) + Exact("NEXT", 20D));
        Assert.Equal(Baseline(plain, "NEXT"), Baseline(pdf, "NEXT"), 0.1D);
        var rule = Assert.Single(pdf.GetPage(1).Paths, path => path.IsStroked && path.StrokeColor?.ToRGBValues() == (1D, 0D, 0D));
        PdfRectangle center = rule.GetBoundingRectangle()!.Value;
        Assert.Equal(36D, center.Left, 0.1D);
        Assert.Equal(523.3D, center.Width, 0.3D);
        Assert.Equal(height, rule.LineWidth, 0.1D);
        // The line of text ends where the next one starts.
        double end = Baseline(pdf, "NEXT") + (841.9D - 36D - Baseline(pdf, "TOP"));
        Assert.Equal(end + 2.5D + height / 2D, center.Bottom, 0.15D);
    }

    // The space after a paragraph with only a group is left out where the page ends, as after text.
    [Fact]
    public void SaveAsPdf_GroupParagraphFitsThePageWithoutTheSpaceAfterIt() {
        using PdfPigDocument pdf = Render(Exact("TOP", 769.9D - BoxHeight - 10D) +
            "<w:p><w:pPr><w:spacing w:before=\"0\" w:after=\"400\" w:line=\"240\" w:lineRule=\"auto\"/></w:pPr><w:r>" + InlineGroup(100D) + "</w:r></w:p>" + Exact("AFTER", 20D));
        Assert.Contains(pdf.GetPage(1).Paths, path => path.IsFilled && path.FillColor?.ToRGBValues() == (0D, 1D, 0D));
        Assert.Contains(pdf.GetPage(2).GetWords(), word => word.Text == "AFTER");
    }

    // A group wider than the text is not squeezed into the line.
    [Theory]
    [InlineData(100D)]
    [InlineData(560D)]
    public void SaveAsPdf_InlineTextStaysBesideAGroup(double width) {
        using PdfPigDocument pdf = Render("<w:p><w:r><w:t>TEXT</w:t></w:r><w:r>" + InlineGroup(width) + "</w:r></w:p>");
        var painted = pdf.GetPage(1).Paths.Select(path => path.GetBoundingRectangle()).Where(box => box.HasValue).Max(box => box!.Value.Width);
        Assert.Equal(width, painted, 0);
        Assert.Single(pdf.GetPage(1).GetWords(), word => word.Text == "TEXT");
    }

    // A text box and a group stand at their anchor in the cell of a table that another cell holds, too.
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_NestedTableCellPlacesItsFloatingText(bool group) {
        string size = $"cx=\"{Emus(200D)}\" cy=\"{Emus(60D)}\"";
        string drawing = AnchoredShape(7, 0, 60D, "FFFFFF", Paragraph("FLOAT", 240), "t").Replace("relativeFrom=\"page\"><wp:posOffset>" + Emus(200D), "relativeFrom=\"column\"><wp:posOffset>" + Emus(80D))
            .Replace("relativeFrom=\"page\"><wp:posOffset>" + Emus(150D), "relativeFrom=\"paragraph\"><wp:posOffset>" + Emus(50D));
        if (group) drawing = drawing.Replace("2010/wordprocessingShape\"><wps:wsp>", "2010/wordprocessingGroup\"><wpg:wgp xmlns:wpg=\"http://schemas.microsoft.com/office/word/2010/wordprocessingGroup\"><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm>" +
            $"<a:off x=\"0\" y=\"0\"/><a:ext {size}/><a:chOff x=\"0\" y=\"0\"/><a:chExt {size}/></a:xfrm></wpg:grpSpPr><wps:wsp>").Replace("</wps:wsp>", "</wps:wsp></wpg:wgp>");
        string inner = "<w:p><w:r><w:t>INNER</w:t></w:r><w:r>" + drawing + "</w:r></w:p>" + Exact("ROOM", 140D);
        using PdfPigDocument pdf = Render(Table(400D, Row(Cell(400D, Exact("OUTER", 20D) + Table(300D, Row(Cell(300D, inner))) + "<w:p/>"))) + "<w:p/>");
        var words = pdf.GetPage(1).GetWords().ToList();
        var text = Assert.Single(words, word => word.Text == "INNER").BoundingBox;
        var floating = Assert.Single(words, word => word.Text == "FLOAT").BoundingBox;
        Assert.InRange(floating.Left - text.Left, 80D, 92D);
        Assert.InRange(text.Top - floating.Top, 45D, 60D);
    }

    // The room an effect takes around a picture adds to the leading its line has, and does not replace it.
    [Fact]
    public void SaveAsPdf_PictureWithEffectsKeepsTheLeadingOfItsLine() {
        double Advance(double extent, int line) {
            using PdfPigDocument pdf = Render(Paragraph("TOP", 240) + Table(200D, Row(Cell(200D, Paragraph(null, line, "<w:rPr><w:sz w:val=\"60\"/></w:rPr>" + InlinePicture(extent))))) + Paragraph("END", 240));
            return Baseline(pdf, "TOP") - Baseline(pdf, "END");
        }

        Assert.Equal(Advance(0D, 480) - Advance(0D, 240), Advance(6D, 480) - Advance(6D, 240), 0.1D);
    }

    [Fact]
    public void SaveAsPdf_HiddenCellMarkKeepsTheFloatingPictureOfItsParagraph() {
        const double height = 60D;
        double Text(string wrap, out int pictures) {
            string picture = Paragraph(null, 240, AnchoredPicture(40D, height, 0D, 0D, wrap, 0, "column"));
            using PdfPigDocument pdf = Render(Table(200D, Row(Cell(200D, picture, "<w:hideMark/>"))) + Paragraph("END", 240));
            pictures = pdf.GetPage(1).GetImages().Count();
            return Baseline(pdf, "END");
        }

        double over = Text("<wp:wrapNone/>", out int first), beside = Text("<wp:wrapSquare wrapText=\"bothSides\"/>", out int second);
        Assert.Equal((1, 1), (first, second));
        // Only the wrapping picture makes the row hold it.
        Assert.Equal(height, over - beside, 0.5D);
    }

    [Theory]
    [InlineData("", true, true)]
    [InlineData(" fill=\"none\"", false, true)]
    [InlineData(" stroke=\"0\"", true, false)]
    public void SaveAsPdf_CustomPathLeavesOutThePaintItTurnsOff(string flags, bool filled, bool stroked) {
        string shape = AnchoredShape(7, 0, 50D, "00FF00", null, "t")
            .Replace("<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom>", "<a:custGeom><a:avLst/><a:pathLst><a:path w=\"100\" h=\"100\"" + flags + ">" +
                "<a:moveTo><a:pt x=\"0\" y=\"0\"/></a:moveTo><a:lnTo><a:pt x=\"100\" y=\"0\"/></a:lnTo><a:lnTo><a:pt x=\"50\" y=\"100\"/></a:lnTo><a:close/></a:path></a:pathLst></a:custGeom>")
            .Replace("<a:ln w=\"12700\"><a:noFill/></a:ln>", "<a:ln w=\"12700\"><a:solidFill><a:srgbClr val=\"FF0000\"/></a:solidFill></a:ln>");
        using PdfPigDocument pdf = Render("<w:p><w:r><w:t>TEXT</w:t></w:r><w:r>" + shape + "</w:r></w:p>");
        var paths = pdf.GetPage(1).Paths;
        Assert.Equal(filled, paths.Any(path => path.IsFilled));
        Assert.Equal(stroked, paths.Any(path => path.IsStroked));
    }

    // The picture of a floating group and one in the line belong to the same paragraph.
    [Fact]
    public void SaveAsPdf_CellPicturesInAndOutsideAGroupShareTheImageLimit() {
        string plain = AnchoredPicture(40D, 40D, 0D, 0D, "<wp:wrapNone/>", 0, "column");
        int from = plain.IndexOf("<pic:pic>", StringComparison.Ordinal), to = plain.IndexOf("</pic:pic>", StringComparison.Ordinal) + "</pic:pic>".Length;
        string size = $"cx=\"{Emus(40D)}\" cy=\"{Emus(40D)}\"";
        string group = (plain.Substring(0, from) + "<wpg:wgp xmlns:wpg=\"http://schemas.microsoft.com/office/word/2010/wordprocessingGroup\"><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm>" +
            $"<a:off x=\"0\" y=\"0\"/><a:ext {size}/><a:chOff x=\"0\" y=\"0\"/><a:chExt {size}/></a:xfrm></wpg:grpSpPr>" + plain.Substring(from, to - from) + "</wpg:wgp>" + plain.Substring(to))
            .Replace("<a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/picture\">", "<a:graphicData uri=\"http://schemas.microsoft.com/office/word/2010/wordprocessingGroup\">");
        using WordDocument document = Load(Table(200D, Row(Cell(200D, Paragraph(null, 240, group + InlinePicture(0D))))) + Paragraph("END", 240));

        Assert.Throws<OfficeLimitExceededException>(() => document.ToPdf(new WordPdfExportOptions { MaxImagesPerParagraph = 1 }));
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { MaxImagesPerParagraph = 2 })
            .ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        Assert.Equal(2, pdf.GetPage(1).GetImages().Count());
    }

    // The value goes into the branch of alternate content that is drawn.
    [Fact]
    public void SaveAsPdf_BoundTextIsWrittenWhereItIsDrawn() {
        using WordDocument document = Load("<w:sdt><w:sdtPr><w:alias w:val=\"Title\"/><w:dataBinding w:xpath=\"/ns1:coreProperties[1]/ns0:title[1]\" w:storeItemID=\"{6C3C8BC8-F283-45AE-878A-BAB7291924A1}\"/></w:sdtPr><w:sdtContent><w:p>" +
            "<mc:AlternateContent xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" xmlns:zz=\"urn:unknown\"><mc:Choice Requires=\"zz\"><w:r><w:t>Other</w:t></w:r></mc:Choice><mc:Fallback><w:r><w:t>Stored</w:t></w:r></mc:Fallback></mc:AlternateContent>" +
            "</w:p></w:sdtContent></w:sdt>" + Exact("END", 20D));
        document.Properties.Title = "BoundTitle";
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions()).ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        Assert.Contains("BoundTitle", pdf.GetPage(1).GetWords().Select(word => word.Text));
    }

    // A text box anchored in front of the bound text keeps its own.
    [Fact]
    public void SaveAsPdf_BoundTextLeavesTheTextBoxBeforeItAlone() {
        string box = AnchoredShape(7, 0, 60D, "FFFFFF", Paragraph("BOX", 240), "t");
        using WordDocument document = Load("<w:sdt><w:sdtPr><w:alias w:val=\"Title\"/><w:dataBinding w:xpath=\"/ns1:coreProperties[1]/ns0:title[1]\" w:storeItemID=\"{6C3C8BC8-F283-45AE-878A-BAB7291924A1}\"/></w:sdtPr><w:sdtContent><w:p>" +
            "<w:r>" + box + "</w:r><w:r><w:t>Stored</w:t></w:r></w:p></w:sdtContent></w:sdt>" + Exact("END", 20D));
        document.Properties.Title = "BoundTitle";
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions()).ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        Assert.Equal(new[] { "BOX", "BoundTitle", "END" }, pdf.GetPage(1).GetWords().Select(word => word.Text).OrderBy(text => text, StringComparer.Ordinal));
    }

    // The control for the author would draw the author's name where the title belongs.
    [Fact]
    public void SaveAsPdf_BoundTextIsNotWrittenIntoAnotherControl() {
        static string Bound(string alias, string element, string content) => "<w:sdt><w:sdtPr><w:alias w:val=\"" + alias + "\"/><w:dataBinding w:xpath=\"/ns1:coreProperties[1]/ns0:" + element +
            "[1]\" w:storeItemID=\"{6C3C8BC8-F283-45AE-878A-BAB7291924A1}\"/></w:sdtPr><w:sdtContent>" + content + "</w:sdtContent></w:sdt>";
        using WordDocument document = Load(Bound("Title", "title", "<w:p>" + Bound("Author", "creator", "<w:r><w:t>Stored</w:t></w:r>") + "<w:r><w:t>Older</w:t></w:r></w:p>") + Exact("END", 20D));
        document.Properties.Title = "BoundTitle";
        document.Properties.Author = "BoundAuthor";
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions()).ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        Assert.Equal(new[] { "BoundTitle", "END" }, pdf.GetPage(1).GetWords().Select(word => word.Text));
    }

    // Centred WordArt in an ordinary control decorates that control; the header's watermark stands on its own.
    [Fact]
    public void SaveAsPdf_DecorationInAControlDoesNotReplaceTheWatermark() {
        static string WordArt(string text) => "<w:r><w:pict><v:shape xmlns:v=\"urn:schemas-microsoft-com:vml\" id=\"_x0000_s1026\" type=\"#_x0000_t136\" " +
            "style=\"position:absolute;width:300pt;height:100pt;z-index:-251658752;mso-position-horizontal:center;mso-position-horizontal-relative:margin;mso-position-vertical:center;mso-position-vertical-relative:margin\" " +
            "fillcolor=\"silver\" stroked=\"f\"><v:textpath style=\"font-family:&quot;Arial&quot;;font-size:1pt\" string=\"" + text + "\"/></v:shape></w:pict></w:r>";
        using PdfPigDocument pdf = Render(Exact("BODY", 20D), "<w:sdt><w:sdtContent><w:p>" + WordArt("ART") + "</w:p></w:sdtContent></w:sdt><w:p>" + WordArt("DRAFT") + "</w:p>");
        Assert.Contains("DRAFT", pdf.GetPage(1).Text);
    }

    [Fact]
    public void SaveAsPdf_PictureInTheTextOfACellGroupIsDrawnOnce() {
        string size = $"cx=\"{Emus(200D)}\" cy=\"{Emus(60D)}\"";
        string group = AnchoredShape(7, 0, 60D, "FFFFFF", Paragraph(null, 240, InlinePicture(0D)), "t").Replace("relativeFrom=\"page\"><wp:posOffset>" + Emus(200D), "relativeFrom=\"column\"><wp:posOffset>" + Emus(10D))
            .Replace("relativeFrom=\"page\"><wp:posOffset>" + Emus(150D), "relativeFrom=\"paragraph\"><wp:posOffset>" + Emus(5D))
            .Replace("2010/wordprocessingShape\"><wps:wsp>", "2010/wordprocessingGroup\"><wpg:wgp xmlns:wpg=\"http://schemas.microsoft.com/office/word/2010/wordprocessingGroup\"><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm>" +
                $"<a:off x=\"0\" y=\"0\"/><a:ext {size}/><a:chOff x=\"0\" y=\"0\"/><a:chExt {size}/></a:xfrm></wpg:grpSpPr><wps:wsp>").Replace("</wps:wsp>", "</wps:wsp></wpg:wgp>");
        using PdfPigDocument pdf = Render(Table(400D, Row(Cell(400D, "<w:p><w:r>" + group + "</w:r></w:p>" + Exact("ROOM", 140D)))) + "<w:p/>");
        Assert.Single(pdf.GetPage(1).GetImages());
    }

    // The text boxes of a shape group are laid out like any other text box, paragraph by paragraph.
    [Fact]
    public void SaveAsPdf_TextBoxInAGroupKeepsItsParagraphs() {
        string box = $"<wps:wsp><wps:cNvSpPr txBox=\"1\"/><wps:spPr><a:xfrm><a:off x=\"{Emus(50D)}\" y=\"0\"/><a:ext cx=\"{Emus(150D)}\" cy=\"{Emus(100D)}\"/></a:xfrm>" +
            "<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></wps:spPr><wps:txbx><w:txbxContent>" + Exact("ONE", 30D) + Exact("TWO", 30D, "<w:jc w:val=\"right\"/>") +
            "</w:txbxContent></wps:txbx><wps:bodyPr lIns=\"0\" tIns=\"0\" rIns=\"0\" bIns=\"0\"/></wps:wsp>";
        string size = $"cx=\"{Emus(200D)}\" cy=\"{Emus(100D)}\"";
        string group = Inline(0D, "<a:graphic><a:graphicData uri=\"http://schemas.microsoft.com/office/word/2010/wordprocessingGroup\"><wpg:wgp xmlns:wpg=\"http://schemas.microsoft.com/office/word/2010/wordprocessingGroup\"><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm>" +
            $"<a:off x=\"0\" y=\"0\"/><a:ext {size}/><a:chOff x=\"0\" y=\"0\"/><a:chExt {size}/></a:xfrm></wpg:grpSpPr>" + box + "</wpg:wgp></a:graphicData></a:graphic>", 200D, 100D);
        using PdfPigDocument pdf = Render("<w:p><w:r>" + group + "</w:r></w:p>");
        Assert.Equal(30D, Baseline(pdf, "ONE") - Baseline(pdf, "TWO"), 1);
        var words = pdf.GetPage(1).GetWords().ToDictionary(word => word.Text);
        Assert.Equal(36D + 50D, words["ONE"].Letters[0].StartBaseLine.X, 0);
        Assert.Equal(36D + 200D, words["TWO"].Letters[2].EndBaseLine.X, 0);
    }

    // Word's page number gallery puts the framed number of a footer inside a content control.
    [Fact]
    public void SaveAsPdf_FramedParagraphInAContentControlStandsBesideTheText() {
        using PdfPigDocument pdf = Render(Exact("BODY", 20D), footer:
            "<w:sdt><w:sdtContent><w:p><w:pPr><w:framePr w:wrap=\"around\" w:vAnchor=\"text\" w:hAnchor=\"margin\" w:xAlign=\"right\" w:y=\"1\"/></w:pPr><w:r><w:t>NUMBER</w:t></w:r></w:p></w:sdtContent></w:sdt>" +
            "<w:p><w:r><w:t>FOOT</w:t></w:r></w:p>");
        Assert.InRange(Baseline(pdf, "FOOT") - Baseline(pdf, "NUMBER"), -1D, 1D);
        Assert.Equal(595.3D - 36D, Assert.Single(pdf.GetPage(1).GetWords(), word => word.Text == "NUMBER").Letters.Last().EndBaseLine.X, 0);
    }

    // Word still draws the page borders a tracked section change took away while it shows the markup.
    [Theory]
    [InlineData(WordPdfMarkupView.AllMarkup, true)]
    [InlineData(WordPdfMarkupView.Final, false)]
    public void SaveAsPdf_PageBordersRemovedByATrackedSectionChangeShowWithTheMarkup(WordPdfMarkupView view, bool drawn) {
        string border = string.Concat(new[] { "top", "left", "bottom", "right" }.Select(side => $"<w:{side} w:val=\"single\" w:sz=\"24\" w:space=\"24\" w:color=\"0000FF\"/>"));
        using WordDocument document = Load("<w:p><w:pPr><w:sectPr><w:pgSz w:w=\"11906\" w:h=\"16838\"/><w:sectPrChange w:id=\"5\" w:author=\"Anna Smith\" w:date=\"2026-01-02T03:04:05Z\"><w:sectPr>" +
            $"<w:pgBorders w:offsetFrom=\"page\">{border}</w:pgBorders></w:sectPr></w:sectPrChange></w:sectPr></w:pPr><w:r><w:t>FIRST</w:t></w:r></w:p>" + Exact("NEXT", 20D));
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { Markup = view })
            .ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        bool BordersPage(int page) => pdf.GetPage(page).Paths.Select(path => path.GetBoundingRectangle()).Any(box => box is { Height: > 700D });
        Assert.Equal(drawn, BordersPage(1));
        Assert.False(BordersPage(2));
    }

    // A row that may break starts on the page of the heading before the table when some of its lines fit there.
    [Fact]
    public void SaveAsPdf_HeadingStaysWithTheFirstLinesOfARowThatBreaks() {
        string lines = string.Concat(Enumerable.Range(1, 6).Select(index => Exact("L" + index, 20D)));
        using PdfPigDocument pdf = Render(Exact("FILLER", 680D) + Exact("HEADING", 20D, "<w:keepNext/>") + Table(200D, Row(Cell(200D, lines))) + Exact("END", 20D));
        Assert.Equal(new[] { "FILLER", "HEADING", "L1", "L2", "L3" }, pdf.GetPage(1).GetWords().Select(word => word.Text));
    }

    // Rows kept with the next one stay together in every layout mode, and the last of them stays with the text after the table.
    [Theory]
    [InlineData(14)]
    [InlineData(15)]
    public void SaveAsPdf_TableOfKeptRowsMovesWithTheTextAfterIt(int mode) {
        using WordDocument document = Load(Exact("FILLER", 720D) + Table(200D, Row(Cell(200D, Exact("R1", 15D, "<w:keepNext/>"))) + Row(Cell(200D, Exact("R2", 15D, "<w:keepNext/>")))) + Exact("NEXT", 30D));
        document.CompatibilitySettings.CompatibilityMode = (WordCompatibilityMode)mode;
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions()).ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        Assert.Equal(new[] { "R1", "R2", "NEXT" }, pdf.GetPage(2).GetWords().Select(word => word.Text));
    }

    // Word stretches watermark text over its shape: one em is as tall as the shape and the text as wide. The watermark can
    // stand in the choice of alternate content or lack Word's name for it, and a deleted one shows while the markup does.
    [Theory]
    [InlineData(0, "<w:r>{0}</w:r>")]
    [InlineData(0, "<w:r><w:pict><v:rect xmlns:v=\"urn:schemas-microsoft-com:vml\" style=\"position:absolute;width:20pt;height:20pt\"/></w:pict>{0}</w:r>")]
    [InlineData(315, "<w:r><mc:AlternateContent xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" xmlns:v=\"urn:schemas-microsoft-com:vml\"><mc:Choice Requires=\"v\">{0}</mc:Choice></mc:AlternateContent></w:r>")]
    [InlineData(315, "<w:del w:id=\"7\" w:author=\"Anna Smith\" w:date=\"2026-01-02T03:04:05Z\"><w:r>{0}</w:r></w:del>")]
    public void SaveAsPdf_WatermarkTextFillsItsShape(int degrees, string content) {
        using PdfPigDocument pdf = Render(Exact("BODY", 20D), "<w:p>" + string.Format(content, $"<w:pict><v:shape xmlns:v=\"urn:schemas-microsoft-com:vml\" id=\"{(degrees == 0 ? "_x0000_s1026" : "PowerPlusWaterMarkObject1")}\" type=\"#_x0000_t136\" " +
            $"style=\"position:absolute;margin-left:0;margin-top:0;width:400pt;height:100pt;rotation:{degrees};z-index:-251658752;mso-position-horizontal:center;mso-position-horizontal-relative:margin;mso-position-vertical:center;mso-position-vertical-relative:margin\" " +
            "fillcolor=\"silver\" stroked=\"f\"><v:textpath style=\"font-family:&quot;Arial&quot;;font-size:1pt\" string=\"DRAFT\"/></v:shape></w:pict>") + "</w:p>");
        var letters = pdf.GetPage(1).Letters.Where(letter => letter.PointSize > 50D).ToList();
        Assert.Equal("DRAFT", string.Concat(letters.Select(letter => letter.Value)));
        double across = letters[4].EndBaseLine.X - letters[0].StartBaseLine.X, up = letters[4].EndBaseLine.Y - letters[0].StartBaseLine.Y;
        Assert.Equal(400D, Math.Sqrt(across * across + up * up), 0);
        Assert.Equal(degrees == 0 ? 0D : 45D, Math.Atan2(up, across) * 180D / Math.PI, 1);
    }

    // Lines of watermark text are centered over each other. The widest fills the width of the shape, and all of them share its height.
    [Fact]
    public void SaveAsPdf_LinesOfAWatermarkShareItsShape() {
        using PdfPigDocument pdf = Render(Exact("BODY", 20D), "<w:p><w:r><w:pict><v:shape xmlns:v=\"urn:schemas-microsoft-com:vml\" id=\"PowerPlusWaterMarkObject1\" type=\"#_x0000_t136\" " +
            "style=\"position:absolute;width:400pt;height:200pt;z-index:-251658752;mso-position-horizontal:center;mso-position-horizontal-relative:page;mso-position-vertical:center;mso-position-vertical-relative:page\" " +
            "fillcolor=\"silver\" stroked=\"f\"><v:textpath style=\"font-family:&quot;Arial&quot;;font-size:1pt\" string=\"TOP&#xA;WIDER\"/></v:shape></w:pict></w:r></w:p>");
        var letters = pdf.GetPage(1).Letters.Where(letter => letter.PointSize > 50D).ToList();
        Assert.Equal("TOPWIDER", string.Concat(letters.Select(letter => letter.Value)));
        double middle = pdf.GetPage(1).Width / 2D, center = pdf.GetPage(1).Height / 2D;
        Assert.Equal(400D, letters[7].EndBaseLine.X - letters[3].StartBaseLine.X, 0);
        Assert.Equal(middle, (letters[0].StartBaseLine.X + letters[2].EndBaseLine.X) / 2D, 0);
        Assert.InRange(letters[3].StartBaseLine.Y, center - 90D, center - 70D);
        Assert.InRange(letters[0].StartBaseLine.Y - letters[3].StartBaseLine.Y, 95D, 115D);
    }

    [Theory]
    [InlineData("page", 306D)]
    [InlineData("margin", 342D)]
    public void SaveAsPdf_WatermarkIsCenteredOnWhatItsShapeRefersTo(string reference, double middle) {
        using WordDocument document = Load(Exact("BODY", 20D), "<w:p><w:r><w:pict><v:shape xmlns:v=\"urn:schemas-microsoft-com:vml\" id=\"PowerPlusWaterMarkObject1\" type=\"#_x0000_t136\" " +
            $"style=\"position:absolute;width:300pt;height:100pt;z-index:-251658752;mso-position-horizontal:center;mso-position-horizontal-relative:{reference};mso-position-vertical:center;mso-position-vertical-relative:{reference}\" " +
            "fillcolor=\"silver\" stroked=\"f\"><v:textpath style=\"font-family:&quot;Arial&quot;;font-size:1pt\" string=\"DRAFT\"/></v:shape></w:pict></w:r></w:p>");
        document.PageSetup.Margins.Left = OfficeLength.Points(144D);
        document.PageSetup.Margins.Right = OfficeLength.Points(72D);
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions()).ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        var letters = pdf.GetPage(1).Letters.Where(letter => letter.PointSize > 50D).ToList();
        Assert.Equal(middle + (pdf.GetPage(1).Width - 612D) / 2D, (letters[0].StartBaseLine.X + letters[4].EndBaseLine.X) / 2D, 0);
    }

    // The default distances around the text of a VML text box take up more than the box has.
    [Theory]
    [InlineData("width:10pt;height:200pt")]
    [InlineData("width:200pt;height:6pt")]
    public void SaveAsPdf_SmallTextBoxKeepsItsText(string size) {
        using PdfPigDocument pdf = Render(VmlCoverTextBox(size, "<w:p><w:r><w:t>IN</w:t></w:r></w:p>") + Exact("BODY", 20D));
        Assert.Contains("BODY", string.Concat(pdf.GetPages().Select(page => page.Text)));
        Assert.Equal("IN", string.Concat(pdf.GetPage(1).Letters.Select(letter => letter.Value)).Replace("BODY", ""));
    }

    [Theory]
    [InlineData("", false)]
    [InlineData("<w:pPr><w:bidi/></w:pPr>", true)]
    public void SaveAsPdf_TextBoxParagraphKeepsItsDirection(string properties, bool rightToLeft) {
        using PdfPigDocument pdf = Render(VmlCoverTextBox("width:300pt;height:60pt",
            "<w:p>" + properties + "<w:r><w:rPr><w:rtl/></w:rPr><w:t xml:space=\"preserve\">12 </w:t></w:r><w:r><w:t>ABC</w:t></w:r></w:p>"));
        double X(string text) => pdf.GetPage(1).Letters.First(letter => letter.Value == text).StartBaseLine.X;
        Assert.Equal(rightToLeft, X("1") > X("A"));
    }

    private static string VmlCoverTextBox(string size, string content) =>
        "<w:sdt><w:sdtPr><w:docPartObj><w:docPartGallery w:val=\"Cover Pages\"/><w:docPartUnique/></w:docPartObj></w:sdtPr><w:sdtContent><w:p><w:r><w:pict>" +
        $"<v:rect xmlns:v=\"urn:schemas-microsoft-com:vml\" style=\"position:absolute;margin-left:72pt;margin-top:72pt;{size}\" stroked=\"f\"><v:textbox><w:txbxContent>{content}</w:txbxContent></v:textbox></v:rect>" +
        "</w:pict></w:r></w:p></w:sdtContent></w:sdt>";

    // The markup shows a moved watermark at both ends; the final document has it only where it went.
    [Theory]
    [InlineData(WordPdfMarkupView.Inline, true)]
    [InlineData(WordPdfMarkupView.Final, false)]
    public void SaveAsPdf_WatermarkMovedAwayIsLeftOutOfTheFinalDocument(WordPdfMarkupView view, bool drawn) {
        using WordDocument document = Load(Exact("BODY", 20D), "<w:p><w:moveFrom w:id=\"7\" w:author=\"Anna Smith\" w:date=\"2026-01-02T03:04:05Z\"><w:r><w:pict><v:shape xmlns:v=\"urn:schemas-microsoft-com:vml\" id=\"PowerPlusWaterMarkObject1\" type=\"#_x0000_t136\" " +
            "style=\"position:absolute;width:300pt;height:100pt;z-index:-251658752;mso-position-horizontal:center;mso-position-vertical:center\" " +
            "fillcolor=\"silver\" stroked=\"f\"><v:textpath style=\"font-family:&quot;Arial&quot;;font-size:1pt\" string=\"DRAFT\"/></v:shape></w:pict></w:r></w:moveFrom></w:p>");
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { Markup = view }).ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        Assert.Equal(drawn, pdf.GetPage(1).Letters.Any(letter => letter.PointSize > 50D));
    }

    // The spaces a line ends with don't take the size of the larger word that starts the next line.
    [Fact]
    public void SaveAsPdf_LargerWordOnTheNextLineLeavesTheLineAboveItsHeight() {
        const string spacing = "<w:pPr><w:spacing w:before=\"0\" w:after=\"0\"/></w:pPr>", next = "</w:p><w:p>" + spacing;
        string word = new('W', 26);
        double Advance(string between) {
            using PdfPigDocument pdf = Render($"<w:p>{spacing}<w:r><w:rPr><w:sz w:val=\"20\"/></w:rPr><w:t xml:space=\"preserve\">TOP AND MORE TEXT BEFORE THE WORD  </w:t></w:r>{between}<w:r><w:rPr><w:sz w:val=\"40\"/></w:rPr><w:t>{word}</w:t></w:r></w:p>");
            return Baseline(pdf, "TOP") - Baseline(pdf, word);
        }
        Assert.Equal(Advance(next), Advance(""), 0.2D);
    }

    // A no-break space sizes its line with its own font, not with the font of the paragraph mark.
    [Fact]
    public void SaveAsPdf_NoBreakSpaceSizesItsLineLikeALetter() {
        static double Height(string text) {
            static string Line(string text, string mark) => $"<w:p><w:pPr><w:spacing w:before=\"0\" w:after=\"0\"/><w:rPr><w:rFonts w:ascii=\"{mark}\" w:hAnsi=\"{mark}\"/></w:rPr></w:pPr>" +
                $"<w:r><w:rPr><w:rFonts w:ascii=\"Arial\" w:hAnsi=\"Arial\"/><w:sz w:val=\"40\"/></w:rPr><w:t xml:space=\"preserve\">{text}</w:t></w:r></w:p>";
            using PdfPigDocument pdf = Render(Line("TOP", "Arial") + Line(text, "Segoe UI") + Line("END", "Arial"));
            return Baseline(pdf, "TOP") - Baseline(pdf, "END");
        }
        Assert.Equal(Height("x"), Height("\u00A0"), 0.2D);
    }

    // A cover page draws its text boxes themselves, not the older copies kept beside them for readers without them.
    [Fact]
    public void SaveAsPdf_CoverPageDrawsItsTextBoxesInsteadOfTheirCopies() {
        string box = AnchoredShape(7, 0, 100D, "FFFFFF", Exact("ONE", 30D) + Exact("TWO", 15D), "t");
        using PdfPigDocument pdf = Render("<w:sdt><w:sdtPr><w:docPartObj><w:docPartGallery w:val=\"Cover Pages\"/><w:docPartUnique/></w:docPartObj></w:sdtPr><w:sdtContent>" +
            "<w:p><w:r><mc:AlternateContent xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\"><mc:Choice Requires=\"wps\">" + box + "</mc:Choice><mc:Fallback><w:pict>" +
            "<v:shape xmlns:v=\"urn:schemas-microsoft-com:vml\" style=\"position:absolute;margin-left:128pt;margin-top:78pt;width:200pt;height:100pt\"><v:textbox><w:txbxContent>" + Exact("COPY", 30D) +
            "</w:txbxContent></v:textbox></v:shape></w:pict></mc:Fallback></mc:AlternateContent></w:r></w:p></w:sdtContent></w:sdt>" + Exact("NEXT", 20D));
        Assert.Equal(new[] { "ONE", "TWO" }, pdf.GetPage(1).GetWords().Select(word => word.Text));
        Assert.Equal(18D, Baseline(pdf, "ONE") - Baseline(pdf, "TWO"), 1);
    }

    // A document that counts its cover page as page zero shows 1 on the page after it.
    [Fact]
    public void SaveAsPdf_PageNumbersCanStartAtZero() {
        using WordDocument document = Load("<w:p><w:r><w:t>COVER</w:t></w:r></w:p><w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:r><w:t>TEXT</w:t></w:r></w:p>",
            footer: "<w:p><w:fldSimple w:instr=\" PAGE \"><w:r><w:t>9</w:t></w:r></w:fldSimple></w:p>");
        document.Sections[0].AddPageNumbering(0);
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        Assert.Equal(new[] { "0COVER", "1TEXT" }, pdf.GetPages().Select(page => page.Text));
    }

    // A text box in a tracked change keeps its fill and outline.
    [Theory]
    [InlineData("del")]
    [InlineData("ins")]
    public void SaveAsPdf_TextBoxInATrackedChangeKeepsItsFill(string change) {
        using PdfPigDocument pdf = Render($"<w:p><w:{change} w:id=\"5\" w:author=\"Anna Smith\" w:date=\"2026-01-02T03:04:05Z\"><w:r>" +
            AnchoredShape(7, 0, 100D, "00FF00", Exact("BOX", 30D), "t") + $"</w:r></w:{change}></w:p>");
        Assert.Contains(pdf.GetPage(1).Paths, path => path.IsFilled && path.GetBoundingRectangle() is { Width: > 100D, Height: > 90D });
    }

    // A hidden horizontal line is not drawn.
    [Theory]
    [InlineData("0")]
    [InlineData("200pt")]
    public void SaveAsPdf_HiddenHorizontalLineIsNotDrawn(string width) {
        using PdfPigDocument pdf = Render(Exact("TOP", 20D) + Paragraph(null, 240, "<w:pict><v:rect xmlns:v=\"urn:schemas-microsoft-com:vml\" xmlns:o=\"urn:schemas-microsoft-com:office:office\" " +
            $"style=\"width:{width};height:3pt;visibility:hidden\" o:hralign=\"center\" o:hr=\"t\" fillcolor=\"red\" stroked=\"f\"/></w:pict>") + Exact("NEXT", 20D));
        Assert.DoesNotContain(pdf.GetPage(1).Paths, path => (path.IsStroked ? path.StrokeColor : path.FillColor)?.ToRGBValues() == (1D, 0D, 0D));
    }
}
