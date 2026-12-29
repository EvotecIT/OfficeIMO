using OfficeIMO.Word.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using UglyToad.PdfPig.Core;
using Xunit;

namespace OfficeIMO.Tests;

// Expected positions follow Microsoft Word 16 PDF exports of documents with tracked changes.
public partial class Word {
    private const string TrackedAuthor = "w:id=\"7\" w:author=\"Reviewer\" w:date=\"2026-12-03T21:09:00Z\"";
    private const string TrackedNumbering = "<w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr>";

    [Theory]
    [InlineData("moveFrom", 1)]
    [InlineData("moveTo", -1)]
    public void SaveAsPdf_MarkupShowsMovedTextInGreenWithDoubleLines(string mark, int side) {
        using PdfPigDocument pdf = RenderTextFlow($"<w:p><w:{mark} {TrackedAuthor}><w:r><w:t>Moved</w:t></w:r></w:{mark}></w:p>",
            string.Format(TextFlowDefaults, string.Empty), markup: WordPdfMarkupView.Inline);
        var letter = pdf.GetPage(1).Letters[0];
        var (red, green, blue) = letter.Color.ToRGBValues();
        Assert.Equal(new[] { 0x2C, 0x62, 0x34 }, new[] { red, green, blue }.Select(value => (int)Math.Round((double)value * 255D)));
        double[] rules = TrackedRules(pdf).Select(rule => rule.Centroid.Y - letter.StartBaseLine.Y).Distinct().ToArray();
        Assert.Equal(2, rules.Length);
        Assert.All(rules, rule => Assert.Equal(side, Math.Sign(rule)));
    }

    [Theory]
    [InlineData("ins", "t", -1, 1)]
    [InlineData("moveTo", "t", -1, 2)]
    [InlineData("del", "delText", 1, 1)]
    [InlineData("moveFrom", "t", 1, 2)]
    public void SaveAsPdf_MarkupMarksTheNumberOfATrackedParagraph(string mark, string text, int side, int rules) {
        using PdfPigDocument pdf = RenderTextFlow(
            $"<w:p><w:pPr>{TrackedNumbering}<w:rPr><w:{mark} {TrackedAuthor}/></w:rPr></w:pPr><w:{mark} {TrackedAuthor}><w:r><w:{text}>Item</w:{text}></w:r></w:{mark}></w:p>",
            string.Format(TextFlowDefaults, string.Empty), markup: WordPdfMarkupView.Inline);
        var letters = pdf.GetPage(1).Letters;
        var number = letters.First(letter => letter.Value == "1");
        Assert.Equal(letters.First(letter => letter.Value == "I").Color.ToRGBValues(), number.Color.ToRGBValues());
        Assert.NotEqual((0D, 0D, 0D), number.Color.ToRGBValues());
        // The rule runs from the number through the tab to the end of the text: below the baseline or through the letters.
        // Moved text has two.
        var lines = TrackedRules(pdf).GroupBy(rule => Math.Round(rule.Centroid.Y, 1)).ToList();
        Assert.Equal(rules, lines.Count);
        Assert.All(lines, line => {
            Assert.Equal(number.StartBaseLine.X, line.Min(rule => rule.Left), 0);
            Assert.Equal(letters.Last().EndBaseLine.X, line.Max(rule => rule.Right), 0);
            Assert.Equal(side, Math.Sign(line.Key - number.StartBaseLine.Y));
        });
    }

    // The paragraphs of a text box have their own numbers, also when the box itself was inserted or deleted.
    [Theory]
    [InlineData("ins")]
    [InlineData("del")]
    public void SaveAsPdf_MarkupKeepsTheListNumbersOfATrackedTextBox(string mark) {
        string box = "<w:r><w:drawing><wp:anchor xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\" distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\" simplePos=\"0\" relativeHeight=\"1\" behindDoc=\"0\" locked=\"0\" layoutInCell=\"1\" allowOverlap=\"1\">" +
            "<wp:simplePos x=\"0\" y=\"0\"/><wp:positionH relativeFrom=\"page\"><wp:posOffset>2540000</wp:posOffset></wp:positionH><wp:positionV relativeFrom=\"page\"><wp:posOffset>2540000</wp:posOffset></wp:positionV>" +
            "<wp:extent cx=\"2540000\" cy=\"1270000\"/><wp:wrapNone/><wp:docPr id=\"1\" name=\"Box\"/><a:graphic xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><a:graphicData uri=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\">" +
            "<wps:wsp xmlns:wps=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\"><wps:cNvSpPr txBox=\"1\"/><wps:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"2540000\" cy=\"1270000\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></wps:spPr>" +
            $"<wps:txbx><w:txbxContent><w:p><w:pPr>{TrackedNumbering}</w:pPr><w:r><w:t>One</w:t></w:r></w:p><w:p><w:pPr>{TrackedNumbering}</w:pPr><w:r><w:t>Two</w:t></w:r></w:p></w:txbxContent></wps:txbx>" +
            "<wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>";
        using PdfPigDocument pdf = RenderTextFlow($"<w:p><w:{mark} {TrackedAuthor}>{box}</w:{mark}></w:p>",
            string.Format(TextFlowDefaults, string.Empty), markup: WordPdfMarkupView.Inline);
        Assert.Equal(new[] { "1.", "One", "2.", "Two" }, pdf.GetPage(1).GetWords().Select(word => word.Text));
    }

    [Fact]
    public void SaveAsPdf_MarkupKeepsTheNumberAChangeRemoved() {
        string body = $"<w:p><w:pPr>{TrackedNumbering}</w:pPr><w:r><w:t>One</w:t></w:r></w:p>" +
            $"<w:p><w:pPr><w:pPrChange {TrackedAuthor}><w:pPr>{TrackedNumbering}</w:pPr></w:pPrChange></w:pPr><w:r><w:t>Two</w:t></w:r></w:p>" +
            $"<w:p><w:pPr>{TrackedNumbering}</w:pPr><w:r><w:t>Three</w:t></w:r></w:p>";
        string styles = string.Format(TextFlowDefaults, string.Empty);

        using (PdfPigDocument pdf = RenderTextFlow(body, styles, markup: WordPdfMarkupView.Inline)) {
            Assert.Equal(new[] { "1.", "One", "2.", "Two", "3.", "Three" }, pdf.GetPage(1).GetWords().Select(word => word.Text));
            // The paragraph has lost its hanging indent, so the number stands at the margin and the text at the next default stop.
            double margin = TextFlowWord(pdf, "2.").X;
            Assert.Equal(18D, TextFlowWord(pdf, "1.").X - margin, 1);
            Assert.Equal(36D, TextFlowWord(pdf, "Two").X - margin, 1);
            PdfRectangle rule = Assert.Single(TrackedRules(pdf));
            Assert.InRange(rule.Right, margin + 5D, margin + 15D);
        }
        using (PdfPigDocument pdf = RenderTextFlow(body, styles, markup: WordPdfMarkupView.Final))
            Assert.Equal(new[] { "1.", "One", "Two", "2.", "Three" }, pdf.GetPage(1).GetWords().Select(word => word.Text));
    }

    [Theory]
    [InlineData("bottom")]
    [InlineData("top")]
    public void SaveAsPdf_MarkupKeepsDeletedParagraphsInTheirBorderGroup(string side) {
        string border = $"<w:pBdr><w:{side} w:val=\"single\" w:sz=\"8\" w:space=\"4\" w:color=\"000000\"/></w:pBdr>";
        string Deleted(string text, string change) => $"<w:p><w:pPr>{border}<w:rPr><w:del {TrackedAuthor}/></w:rPr>{change}</w:pPr>" +
            $"<w:del {TrackedAuthor}><w:r><w:delText>{text}</w:delText></w:r></w:del></w:p>";
        using PdfPigDocument pdf = RenderTextFlow(
            Deleted("One", string.Empty) + Deleted("Two", $"<w:pPrChange {TrackedAuthor}><w:pPr>{TrackedNumbering}</w:pPr></w:pPrChange>") + "<w:p/>",
            string.Format(TextFlowDefaults, string.Empty), markup: WordPdfMarkupView.Inline);
        // Neighbours with the same border share one rule, below the last of them or above the first.
        PdfRectangle rule = Assert.Single(TrackedRules(pdf), bounds => bounds.Width > 200D);
        if (side == "bottom") Assert.True(rule.Top < TextFlowWord(pdf, "Two").Y);
        else Assert.True(rule.Bottom > TextFlowWord(pdf, "One").Y);
    }

    [Fact]
    public void SaveAsPdf_MarkupPlacesARemovedNumberInACellNarrowerThanItsTab() {
        using PdfPigDocument pdf = RenderTextFlow(
            "<w:tbl><w:tblPr><w:tblW w:w=\"560\" w:type=\"dxa\"/><w:tblLayout w:type=\"fixed\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"560\"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w=\"560\" w:type=\"dxa\"/></w:tcPr>" +
            $"<w:p><w:pPr><w:pPrChange {TrackedAuthor}><w:pPr>{TrackedNumbering}</w:pPr></w:pPrChange></w:pPr><w:r><w:t>x</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p/>",
            string.Format(TextFlowDefaults, string.Empty), markup: WordPdfMarkupView.Inline);
        Assert.True(TextFlowWord(pdf, "x").Y < TextFlowWord(pdf, "1.").Y);
    }

    /// <summary>The extents of the underlines and strikes on the first page.</summary>
    private static List<PdfRectangle> TrackedRules(PdfPigDocument pdf) => pdf.GetPage(1).Paths.Where(path => path.IsStroked || path.IsFilled)
        .Select(path => path.GetBoundingRectangle()!.Value).Where(bounds => bounds.Width > 3D && bounds.Height < 2D).ToList();
}
