using UglyToad.PdfPig.Core;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

// The shading and borders of paragraphs in table cells.
public sealed partial class WordPdfWordLayoutTests {
    private static string FramedParagraph(string text, string frame, double before = 0D, double after = 0D, double left = 0D) =>
        $"<w:p><w:pPr>{frame}<w:spacing w:before=\"{Twips(before)}\" w:after=\"{Twips(after)}\" w:line=\"240\" w:lineRule=\"exact\"/><w:ind w:left=\"{Twips(left)}\"/></w:pPr><w:r><w:t>{text}</w:t></w:r></w:p>";

    private static string Shade(string fill, string pattern = "clear") => $"<w:shd w:val=\"{pattern}\" w:color=\"auto\" w:fill=\"{fill}\"/>";

    private static string Box(string style = "single") => "<w:pBdr>" + string.Concat(new[] { "top", "left", "bottom", "right" }
        .Select(side => $"<w:{side} w:val=\"{style}\" w:sz=\"16\" w:space=\"4\" w:color=\"0000FF\"/>")) + "</w:pBdr>";

    // The filled areas and lines of a color as one box per touching group, from the top of the page.
    private static List<PdfRectangle> Painted(PdfPigDocument pdf, int page, double red, double green, double blue) =>
        pdf.GetPage(page).Paths.Where(path => !path.IsClipping && (path.IsFilled ? path.FillColor : path.StrokeColor) is { } color &&
                color.ToRGBValues() is var (r, g, b) && Math.Abs(r - red) < .01D && Math.Abs(g - green) < .01D && Math.Abs(b - blue) < .01D)
            .Select(path => path.GetBoundingRectangle()!.Value).OrderByDescending(box => box.Top).ToList();

    // Shading starts below the space before the paragraph and reaches 1.5 points past its indents. It covers the space to a
    // neighbour that is shaded too, in any color, but not when their indents differ.
    [Theory]
    [InlineData("FF0000", 0D, 22D)]
    [InlineData("00FF00", 0D, 22D)]
    [InlineData("00FF00", 9D, 12D)]
    [InlineData(null, 0D, 12D)]
    public void SaveAsPdf_ShadingOfACellParagraphReachesAShadedNeighbour(string? next, double indent, double height) {
        using PdfPigDocument pdf = Render(Table(200D, Row(Cell(200D, FramedParagraph("FIRST", Shade("FF0000"), 6D, 10D) +
            FramedParagraph("SECOND", next == null ? "" : Shade(next), 14D, 0D, indent)))) + Paragraph("END", 240));
        List<PdfRectangle> fills = Painted(pdf, 1, 1D, 0D, 0D);
        PdfRectangle first = fills[0];
        Assert.Equal(height, first.Height, 0.05D);
        Assert.Equal(200D - 10.8D + 3D, first.Width, 0.05D);
        Assert.Equal(841.9D - 36D - 6D, first.Top, 0.05D);
        if (next == null) return;
        PdfRectangle second = next == "FF0000" ? fills[1] : Assert.Single(Painted(pdf, 1, 0D, 1D, 0D));
        // The larger space is kept. What the first paragraph does not cover of it belongs to the second.
        Assert.Equal(indent > 0D ? 14D : 0D, first.Bottom - second.Top, 0.05D);
        Assert.Equal(indent, second.Left - first.Left, 0.05D);
    }

    // Borders stand outside the text and take their space and width from the row. The style "none" keeps only the space.
    [Theory]
    [InlineData("single", 12D)]
    [InlineData("none", 8D)]
    [InlineData("nil", 0D)]
    public void SaveAsPdf_BordersOfACellParagraphTakeRoom(string style, double room) {
        PdfPigDocument Document(string frame) => Render(Table(200D, Row(Cell(200D, FramedParagraph("CELL", frame)))) + Paragraph("END", 240));
        using PdfPigDocument plain = Document("");
        using PdfPigDocument framed = Document(Box(style) + Shade("FF0000"));
        Assert.Equal(room / 2D, Baseline(plain, "CELL") - Baseline(framed, "CELL"), 0.05D);
        Assert.Equal(room, Baseline(plain, "END") - Baseline(framed, "END"), 0.05D);
        PdfRectangle fill = Assert.Single(Painted(framed, 1, 1D, 0D, 0D));
        Assert.Equal(12D + (style == "nil" ? 0D : 8D), fill.Height, 0.05D);
        List<PdfRectangle> lines = Painted(framed, 1, 0D, 0D, 1D);
        Assert.Equal(style == "single" ? 4 : 0, lines.Count);
        // Two upright lines of the full height at the outer edges, past the shading.
        if (style == "single") Assert.Equal(new[] { fill.Left - 1D, fill.Right + 1D }, lines.Where(line => line.Height > 10D).Select(line => line.Centroid.X).OrderBy(x => x)
            .Select((x, side) => side == 0 ? Math.Max(x, fill.Left - 1D) : Math.Min(x, fill.Right + 1D)));
    }

    // Neighbours with the same borders share one box, which stays open where the cell goes on to the next page.
    [Fact]
    public void SaveAsPdf_BoxAroundCellParagraphsGoesOnToTheNextPage() {
        string line = FramedParagraph("LINE", Box() + Shade("FF0000"), 0D, 6D);
        using PdfPigDocument pdf = Render(Table(200D, Row(Cell(200D, string.Concat(Enumerable.Repeat(line, 60))))) + Paragraph("END", 240));
        Assert.Equal(2, pdf.NumberOfPages);
        foreach (int page in new[] { 1, 2 }) {
            Assert.Single(Painted(pdf, page, 0D, 0D, 1D), box => box.Width > 100D);
            List<PdfRectangle> fills = Painted(pdf, page, 1D, 0D, 0D);
            for (int index = 1; index < fills.Count; index++) Assert.Equal(fills[index - 1].Bottom, fills[index].Top, 0.05D);
        }
        Assert.Equal(841.9D - 36D - 1D, Painted(pdf, 1, 0D, 0D, 1D).First(box => box.Width > 100D).Centroid.Y, 0.1D);
    }

    // A pattern is drawn as the mix of its colors, and automatic text is white on dark shading.
    [Fact]
    public void SaveAsPdf_PatternShadingOfACellParagraphMixesItsColors() {
        using PdfPigDocument pdf = Render(Table(200D, Row(Cell(200D, FramedParagraph("CELL", Shade("FF0000", "pct80"))
            .Replace("<w:t>", "<w:rPr><w:color w:val=\"auto\"/></w:rPr><w:t>")))) + Paragraph("END", 240));
        Assert.Single(Painted(pdf, 1, 0.2D, 0D, 0D));
        (double r, double g, double b) = pdf.GetPage(1).Letters.First(letter => letter.Value == "C").Color.ToRGBValues();
        Assert.Equal((1D, 1D, 1D), (r, g, b));
    }

    // A picture in the text of a turned cell does not take the shading away.
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_TurnedCellParagraphKeepsItsShading(bool picture) {
        const string Picture = "<w:r><w:pict><v:shape xmlns:v=\"urn:schemas-microsoft-com:vml\" type=\"#_x0000_t75\" style=\"width:8pt;height:8pt\"><v:imagedata r:id=\"{image}\"/></v:shape></w:pict></w:r>";
        string content = FramedParagraph("CELL", Shade("FF0000"));
        if (picture) content = content.Replace("</w:p>", Picture + "</w:p>");
        using PdfPigDocument pdf = Render(Table(200D, Row(Cell(200D, content, "<w:textDirection w:val=\"btLr\"/>"))) + Paragraph("END", 240));
        Assert.Equal(picture ? 1 : 0, pdf.GetPage(1).NumberOfImages);
        Assert.Contains(pdf.GetPage(1).Paths, path => path.IsFilled && path.FillColor!.ToRGBValues() == (1D, 0D, 0D));
    }

    // The shading of a cell without margins stays between the lines of the grid, also below a table inside the cell.
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_ShadingOfACellParagraphLeavesTheGridVisible(bool nested) {
        string grid = "<w:tblBorders>" + string.Concat(new[] { "top", "left", "bottom", "right", "insideH", "insideV" }
            .Select(side => $"<w:{side} w:val=\"single\" w:sz=\"32\" w:space=\"0\" w:color=\"000000\"/>")) + "</w:tblBorders>";
        string content = (nested ? Table(80D, Row(Cell(80D, Paragraph("INNER", 240)))) : null) + FramedParagraph("CELL", Shade("FF0000"));
        string row = Row(Cell(200D, content, "<w:tcMar><w:left w:w=\"0\" w:type=\"dxa\"/><w:right w:w=\"0\" w:type=\"dxa\"/></w:tcMar>"));
        using PdfPigDocument pdf = Render(Table(200D, row, grid) + Paragraph("END", 240));
        Assert.Equal(200D - 4D, Assert.Single(Painted(pdf, 1, 1D, 0D, 0D)).Width, 0.05D);
    }
}
