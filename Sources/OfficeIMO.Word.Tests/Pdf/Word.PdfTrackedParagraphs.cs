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

    /// <summary>The extents of the underlines and strikes on the first page.</summary>
    private static List<PdfRectangle> TrackedRules(PdfPigDocument pdf) => pdf.GetPage(1).Paths.Where(path => path.IsStroked || path.IsFilled)
        .Select(path => path.GetBoundingRectangle()!.Value).Where(bounds => bounds.Width > 3D && bounds.Height < 2D).ToList();
}
