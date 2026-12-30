using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using W = DocumentFormat.OpenXml.Wordprocessing;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    private const string RunningGroupNamespaces = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\" " +
        "xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" xmlns:wpg=\"http://schemas.microsoft.com/office/word/2010/wordprocessingGroup\" xmlns:wps=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\"";

    // Text of a header goes on below a shape or a shape group that wraps it, and a group shares its paragraph with separate boxes.
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void SaveAsPdf_HeaderTextClearsAWrappingShape(bool group) {
        using WordDocument document = WordDocument.Create();
        document.PageSetup.Header.AddParagraph("HEADING").Edit(p => p.PrependChild(new W.Run(
            RunningGroupDrawing(72, 36, 468, 60, "<wp:wrapSquare wrapText=\"bothSides\"/>", RunningGroupBar, group))));
        document.AddParagraph("BODY");

        var words = RunningGroupWords(document, out double[] bars);
        Assert.Equal(792D - 36D, Assert.Single(bars), 1);
        Assert.True(words["HEADING"] < 792D - 96D, $"The text sits beside the group at {words["HEADING"]}.");
        Assert.True(words["BODY"] < words["HEADING"]);
    }

    [Fact]
    public void SaveAsPdf_HeaderShapeGroupIsDrawnBesideASeparateTextBox() {
        using WordDocument document = WordDocument.Create();
        document.PageSetup.Header.AddParagraph().Edit(p => p.Append(
            new W.Run(RunningGroupDrawing(72, 150, 200, 40, "<wp:wrapNone/>", RunningGroupBar)),
            new W.Run(RunningGroupDrawing(300, 200, 200, 40, "<wp:wrapNone/>", RunningTextBox("SEPARATE"), group: false))));
        document.AddParagraph("BODY");

        var words = RunningGroupWords(document, out double[] bars);
        Assert.Equal(792D - 150D, Assert.Single(bars), 1);
        Assert.InRange(words["SEPARATE"], 792D - 240D, 792D - 200D);
        // Neither drawing takes room in the header, so the body starts at the top margin.
        Assert.InRange(words["BODY"], 792D - 72D - 20D, 792D - 72D);
    }

    // The text of a shape in a group keeps its font, size, insets and vertical alignment, in headers and in the body. The inner
    // group's own coordinates start at -100 points, so the shape at -50 stands 50 points into it.
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void SaveAsPdf_TextInAGroupedShapeIsLaidOutInItsShape(bool header) {
        const int point = 12700;
        string inner = $"<wpg:grpSp><wpg:cNvPr id=\"8\" name=\"Inner\"/><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"{300 * point}\" cy=\"{100 * point}\"/>" +
            $"<a:chOff x=\"{-100 * point}\" y=\"0\"/><a:chExt cx=\"{300 * point}\" cy=\"{100 * point}\"/></a:xfrm></wpg:grpSpPr><wps:wsp><wps:cNvPr id=\"7\" name=\"Box\"/><wps:cNvSpPr/><wps:spPr><a:xfrm>" +
            $"<a:off x=\"{-50 * point}\" y=\"{20 * point}\"/><a:ext cx=\"{200 * point}\" cy=\"{60 * point}\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val=\"0000FF\"/></a:solidFill></wps:spPr>" +
            "<wps:txbx><w:txbxContent><w:p><w:pPr><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"240\" w:lineRule=\"auto\"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii=\"Arial\" w:hAnsi=\"Arial\"/><w:sz w:val=\"36\"/></w:rPr><w:t>GROUPED</w:t></w:r></w:p></w:txbxContent></wps:txbx>" +
            $"<wps:bodyPr lIns=\"{10 * point}\" tIns=\"0\" rIns=\"0\" bIns=\"0\" anchor=\"b\"/></wps:wsp></wpg:grpSp>";
        using WordDocument document = WordDocument.Create();
        WordParagraph anchor = header ? document.PageSetup.Header.AddParagraph() : document.AddParagraph();
        anchor.Edit(p => p.Append(new W.Run(RunningGroupDrawing(100, 200, 300, 100, "<wp:wrapNone/>", inner))));
        document.AddParagraph("BODY");
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes());

        var page = pdf.GetPage(1);
        UglyToad.PdfPig.Core.PdfRectangle shape = Assert.Single(page.Paths, path => path.IsFilled).GetBoundingRectangle()!.Value;
        Assert.Equal(150D, shape.Left, 1);
        var letters = page.Letters.Where(letter => letter.PointSize > 17D).ToList();
        Assert.Equal("GROUPED", string.Concat(letters.Select(letter => letter.Value)));
        Assert.All(letters, letter => Assert.Matches("Arial|LiberationSans", letter.FontName));
        Assert.Equal(160D, letters[0].StartBaseLine.X, 1);
        Assert.InRange(letters[0].StartBaseLine.Y - shape.Bottom, 3D, 5D);
    }

    // A group placed on the page over the footer's line moves that line out of its way without failing the export.
    [Fact]
    public void SaveAsPdf_FooterLineAvoidsAWrappingShapeGroup() {
        using WordDocument document = WordDocument.Create();
        document.PageSetup.Footer.AddParagraph("CLOSING").Edit(p => p.PrependChild(new W.Run(
            RunningGroupDrawing(0, 740, 612, 50, "<wp:wrapSquare wrapText=\"bothSides\"/>", RunningGroupBar))));
        document.AddParagraph("BODY");

        var words = RunningGroupWords(document, out double[] bars);
        Assert.Equal(52D, Assert.Single(bars), 1);
        Assert.True(words["CLOSING"] > 52.5D, $"The footer line runs under the group at {words["CLOSING"]}.");
    }

    // A chart in a group is laid out for the size the group gives it, over the shapes that come before it.
    [Fact]
    public void SaveAsPdf_ChartInAShapeGroupIsDrawnWhereTheGroupShowsIt() {
        // The narrow chart is smaller than the usual chart canvas and is not squeezed for it.
        Assert.InRange(TitleProportion(150) / TitleProportion(100), 0.98D, 1.02D);
    }

    private static double TitleProportion(int width) {
        using WordDocument document = GroupedChart(new[] { (width, 100) });
        using var saved = new MemoryStream();
        OfficeConversionReport report = document.SaveAsPdf(saved, new WordPdfExportOptions { IncludePageNumbers = false });
        Assert.DoesNotContain(report.Diagnostics, diagnostic => diagnostic.Code is "unsupported-chart" or "native-shape-group-unsupported");
        using PdfPigDocument pdf = PdfPigDocument.Open(saved.ToArray());
        var letters = pdf.GetPage(1).Letters;
        string text = string.Concat(letters.Select(letter => letter.Value));
        var first = letters[text.IndexOf("GROUPED", StringComparison.Ordinal)].StartBaseLine;
        var end = letters[text.IndexOf("GROUPED", StringComparison.Ordinal) + 6];
        // The title is centred over the chart, which starts 200 points across and 300 points down and shows at twice its width.
        Assert.InRange((first.X + end.EndBaseLine.X) / 2D, 195D + width, 205D + width);
        Assert.InRange(first.Y, 792D - 340D, 792D - 300D);
        return (end.EndBaseLine.X - first.X) / end.GlyphRectangle.Height;
    }

    // Every size from 1 to 60 points both ways and some long thin ones, with a chart that is drawn and with one that is not.
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void SaveAsPdf_ChartsOfAnySizeInAShapeGroupKeepTheRestOfTheDocument(bool undrawn) {
        int step = undrawn ? 1 : 7;
        var sizes = Enumerable.Range(1, 60).Where(width => width % step == 1 % step).SelectMany(width => Enumerable.Range(1, 60).Where(height => height % step == 1 % step), (width, height) => (width, height))
            .Concat(new[] { (1, 200), (200, 1), (1, 150), (2, 195), (200, 2) }).ToArray();
        using WordDocument document = GroupedChart(sizes, undrawn);
        using var saved = new MemoryStream();
        OfficeConversionReport report = document.SaveAsPdf(saved, new WordPdfExportOptions { IncludePageNumbers = false });
        Assert.Equal(undrawn, report.Diagnostics.Any(diagnostic => diagnostic.Code == "unsupported-chart"));
        Assert.DoesNotContain(report.Diagnostics, diagnostic => diagnostic.Code == "native-shape-group-unsupported");
        using PdfPigDocument pdf = PdfPigDocument.Open(saved.ToArray());
        Assert.Contains("BODY", string.Concat(pdf.GetPage(1).Letters.Select(letter => letter.Value)));
    }

    private static WordDocument GroupedChart((int Width, int Height)[] sizes, bool undrawn = false) {
        WordDocument document = WordDocument.Create();
        WordChart chart = document.AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "Q1", "Q2" }, new[] { new OfficeSeries("North", new[] { 4d, 6d }) }), new OfficeChartOptions { Title = "GROUPED" });
        // Without its bars the chart is replaced by a frame with a note.
        if (undrawn) WordChartXml.Edit(document, chart, space => space.Descendants<DocumentFormat.OpenXml.Drawing.Charts.BarChart>().Single().Remove());
        const int point = 12700;
        string Frame(string graphic, int width, int height) => $"<wpg:grpSp><wpg:cNvPr id=\"8\" name=\"Inner\"/><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm><a:off x=\"{100 * point}\" y=\"0\"/><a:ext cx=\"{2 * width * point}\" cy=\"{2 * height * point}\"/>" +
            $"<a:chOff x=\"0\" y=\"0\"/><a:chExt cx=\"{width * point}\" cy=\"{height * point}\"/></a:xfrm></wpg:grpSpPr><wpg:graphicFrame><wpg:cNvPr id=\"9\" name=\"Chart\"/><wpg:cNvFrPr/><wpg:xfrm><a:off x=\"0\" y=\"0\"/>" +
            $"<a:ext cx=\"{width * point}\" cy=\"{height * point}\"/></wpg:xfrm>{graphic}</wpg:graphicFrame></wpg:grpSp>";
        document.Paragraphs[0].Edit(p => {
            W.Drawing inline = p.Descendants<W.Drawing>().Single();
            inline.Parent!.ReplaceChild(RunningGroupDrawing(100, 300, 400, 200, "<wp:wrapNone/>",
                string.Concat(sizes.Select(size => Frame(inline.Descendants<DocumentFormat.OpenXml.Drawing.Graphic>().Single().OuterXml, size.Width, size.Height)))), inline);
        });
        document.AddParagraph("BODY");
        return document;
    }

    private static Dictionary<string, double> RunningGroupWords(WordDocument document, out double[] bars) {
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes());
        var letters = pdf.GetPage(1).Letters;
        string text = string.Concat(letters.Select(letter => letter.Value));
        bars = pdf.GetPage(1).Paths.Where(path => path.IsFilled).Select(path => path.GetBoundingRectangle()!.Value.Top).ToArray();
        return new[] { "SEPARATE", "HEADING", "CLOSING", "BODY" }.Where(text.Contains)
            .ToDictionary(word => word, word => letters[text.IndexOf(word, StringComparison.Ordinal)].StartBaseLine.Y);
    }

    private const string RunningGroupBar = "<wps:wsp><wps:cNvPr id=\"9\" name=\"Bar\"/><wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"@W\" cy=\"@H\"/></a:xfrm>" +
        "<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val=\"0000FF\"/></a:solidFill></wps:spPr><wps:bodyPr/></wps:wsp>";

    private static string RunningTextBox(string text, string body = "<wps:bodyPr lIns=\"0\" tIns=\"0\" rIns=\"0\" bIns=\"0\"/>") =>
        "<wps:wsp><wps:cNvSpPr txBox=\"1\"/><wps:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"@W\" cy=\"@H\"/></a:xfrm>" +
        "<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom><a:noFill/></wps:spPr><wps:txbx><w:txbxContent><w:p><w:r><w:t>" + text + "</w:t></w:r></w:p></w:txbxContent></wps:txbx>" + body + "</wps:wsp>";

    /// <summary>A drawing anchored to the page, in points.</summary>
    private static W.Drawing RunningGroupDrawing(int x, int y, int width, int height, string wrap, string content, bool group = true, string? horizontal = null, string? vertical = null) {
        string cx = (width * 12700L).ToString(System.Globalization.CultureInfo.InvariantCulture), cy = (height * 12700L).ToString(System.Globalization.CultureInfo.InvariantCulture);
        if (group) content = "<wpg:wgp><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"@W\" cy=\"@H\"/><a:chOff x=\"0\" y=\"0\"/><a:chExt cx=\"@W\" cy=\"@H\"/></a:xfrm></wpg:grpSpPr>" + content + "</wpg:wgp>";
        return new W.Drawing(("<w:drawing " + RunningGroupNamespaces + "><wp:anchor distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\" simplePos=\"0\" relativeHeight=\"" + (251658240 + y) + "\" behindDoc=\"0\" locked=\"0\" layoutInCell=\"1\" allowOverlap=\"1\">" +
            "<wp:simplePos x=\"0\" y=\"0\"/><wp:positionH relativeFrom=\"page\">" + (horizontal ?? "<wp:posOffset>" + x * 12700L + "</wp:posOffset>") + "</wp:positionH>" +
            "<wp:positionV relativeFrom=\"page\">" + (vertical ?? "<wp:posOffset>" + y * 12700L + "</wp:posOffset>") + "</wp:positionV><wp:extent cx=\"@W\" cy=\"@H\"/><wp:effectExtent l=\"0\" t=\"0\" r=\"0\" b=\"0\"/>" + wrap +
            "<wp:docPr id=\"" + (100 + y) + "\" name=\"Drawing\"/><wp:cNvGraphicFramePr/><a:graphic><a:graphicData uri=\"http://schemas.microsoft.com/office/word/2010/wordprocessing" + (group ? "Group" : "Shape") + "\">" + content +
            "</a:graphicData></a:graphic></wp:anchor></w:drawing>").Replace("@W", cx).Replace("@H", cy));
    }
}
