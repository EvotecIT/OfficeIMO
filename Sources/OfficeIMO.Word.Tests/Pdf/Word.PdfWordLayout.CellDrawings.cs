using System.Globalization;
using System.Text.RegularExpressions;
using OfficeIMO.Word;
using UglyToad.PdfPig.Core;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

// Floating drawings anchored in table cells.
public sealed partial class WordPdfWordLayoutTests {
    // A box of 60 by 30 points.
    private static string CellShape(string horizontal, double x, string vertical, double y, string wrap) => AnchoredShape("rect", 60D, 30D)
        .Replace($"<wp:positionH relativeFrom=\"page\"><wp:posOffset>{Emus(100D)}", $"<wp:positionH relativeFrom=\"{horizontal}\"><wp:posOffset>{Emus(x)}")
        .Replace($"<wp:positionV relativeFrom=\"page\"><wp:posOffset>{Emus(150D)}", $"<wp:positionV relativeFrom=\"{vertical}\"><wp:posOffset>{Emus(y)}")
        .Replace("<wp:wrapNone/>", wrap == "wrapSquare" ? "<wp:wrapSquare wrapText=\"bothSides\"/>" : $"<wp:{wrap}/>");

    // The second cell reaches from 136 to 336 points, its content from 141.4 points.
    private static string ShapeInCell(string content) =>
        Table(300D, Row(Cell(100D, Paragraph("SIDE", 240)) + Cell(200D, content))) + Paragraph("END", 240);

    private const double RowTop = 841.9D - 36D;

    // Text wraps around a drawing in a cell only inside the cell, so the drawing is kept between its borders and below its
    // top. One that text runs over stays where its offsets put it.
    [Theory]
    [InlineData("wrapSquare", 200D, 0D, 276D, 0D)]
    [InlineData("wrapSquare", -30D, 0D, 136D, 0D)]
    [InlineData("wrapSquare", 20D, -40D, 161.4D, 0D)]
    [InlineData("wrapTopAndBottom", 200D, 0D, 276D, 0D)]
    [InlineData("wrapNone", 200D, 0D, 341.4D, 0D)]
    [InlineData("wrapNone", -30D, -10D, 111.4D, -10D)]
    [InlineData("wrapSquare", 200D, 0D, 276D, 0D, true)]
    [InlineData("wrapNone", 200D, 0D, 341.4D, 0D, true)]
    public void SaveAsPdf_WrappedDrawingStaysInItsCell(string wrap, double x, double y, double left, double top, bool deleted = false) {
        string content = Paragraph(null, 240, CellShape("column", x, "paragraph", y, wrap));
        if (deleted) content = Regex.Replace(content, "<w:r>.*</w:r>", run => "<w:del w:id=\"1\" w:author=\"A\" w:date=\"2024-01-01T00:00:00Z\">" + run.Value + "</w:del>");
        using PdfPigDocument pdf = RenderIn(WordCompatibilityMode.Word2013, ShapeInCell(content));
        PdfRectangle box = RedPath(pdf).GetBoundingRectangle()!.Value;
        Assert.Equal(left, box.Left, 0.1D);
        Assert.Equal(top, RowTop - box.Top, 0.1D);
    }

    // A distance from the page or its margins is a distance from the top of the cell's content, whichever paragraph holds the
    // drawing. Older documents can place a drawing on the page although a cell anchors it.
    [Theory]
    [InlineData(WordCompatibilityMode.Word2013, "page", 0, 236D, 50D)]
    [InlineData(WordCompatibilityMode.Word2010, "margin", 1, 241.4D, 50D)]
    [InlineData(WordCompatibilityMode.Word2010, "page", 0, 100D, 14D)]
    [InlineData(WordCompatibilityMode.Word2010, "margin", 0, 136D, 50D)]
    public void SaveAsPdf_LaterCellParagraphPlacesItsDrawing(WordCompatibilityMode mode, string frame, int inCell, double left, double top) {
        string shape = CellShape(frame, 100D, frame, 50D, "wrapNone").Replace("layoutInCell=\"1\"", $"layoutInCell=\"{inCell}\"");
        using PdfPigDocument pdf = RenderIn(mode, ShapeInCell(Paragraph("FIRST", 480) + Paragraph("SECOND", 240, shape)));
        PdfRectangle box = RedPath(pdf).GetBoundingRectangle()!.Value;
        // The table of an older document starts one cell margin further left.
        Assert.Equal(mode == WordCompatibilityMode.Word2010 && inCell == 1 ? left - 5.4D : left, box.Left, 0.1D);
        Assert.Equal(top, RowTop - box.Top, 0.1D);
    }

    // The text above a drawing's paragraph makes way for it. The drawing does not follow its paragraph down.
    [Fact]
    public void SaveAsPdf_CellTextMakesWayForADrawingBelowIt() {
        using PdfPigDocument pdf = RenderIn(WordCompatibilityMode.Word2013, ShapeInCell(Paragraph("FIRST", 240) +
            Paragraph("SECOND", 240, CellShape("column", 0D, "paragraph", -8D, "wrapTopAndBottom"))));
        using PdfPigDocument plain = RenderIn(WordCompatibilityMode.Word2013, ShapeInCell(Paragraph("FIRST", 240) + Paragraph("SECOND", 240)));
        double line = Baseline(plain, "FIRST") - Baseline(plain, "SECOND");
        PdfRectangle box = RedPath(pdf).GetBoundingRectangle()!.Value;
        Assert.Equal(line - 8D, RowTop - box.Top, 0.1D);
        Assert.Equal(box.Bottom - RowTop, Baseline(pdf, "FIRST") - Baseline(plain, "FIRST"), 0.1D);
        Assert.Equal(line, Baseline(pdf, "FIRST") - Baseline(pdf, "SECOND"), 0.1D);
    }

    // Text stands beside a drawing where at least a quarter of an inch is free, in the body and in a cell.
    [Theory]
    [InlineData(17.5D, false, false)]
    [InlineData(18.5D, true, false)]
    [InlineData(17.5D, false, true)]
    [InlineData(18.5D, true, true)]
    public void SaveAsPdf_TextNeedsAQuarterInchBesideADrawing(double gap, bool used, bool inCell) {
        string text = Paragraph("i i i i i i i i", 240, CellShape("column", gap, "paragraph", 0D, "wrapSquare"));
        using PdfPigDocument pdf = RenderIn(WordCompatibilityMode.Word2013, inCell ? ShapeInCell(text) : text);
        PdfRectangle box = RedPath(pdf).GetBoundingRectangle()!.Value;
        Assert.Equal(used, pdf.GetPage(1).GetWords().Any(word => word.Text == "i" && word.BoundingBox.Right < box.Left));
        Assert.Contains(pdf.GetPage(1).GetWords(), word => word.Text == "i" && word.BoundingBox.Left > box.Right);
    }

    // In documents of Word 2010 and before, the column of a drawing starts where its line does. Beside an earlier drawing that
    // line starts further in. A drawing of the same paragraph that text wraps around does not count for another such one.
    [Theory]
    [InlineData(WordCompatibilityMode.Word2010, "column", "wrapNone", false, 146D)]
    [InlineData(WordCompatibilityMode.Word2010, "column", "wrapSquare", false, 146D)]
    [InlineData(WordCompatibilityMode.Word2010, "column", "wrapSquare", true, 86D)]
    [InlineData(WordCompatibilityMode.Word2010, "margin", "wrapNone", false, 86D)]
    [InlineData(WordCompatibilityMode.Word2013, "column", "wrapSquare", false, 86D)]
    public void SaveAsPdf_OlderColumnStartsBesideAnEarlierDrawing(WordCompatibilityMode mode, string reference, string wrap, bool sameParagraph, double left) {
        string earlier = CellShape("margin", 0D, "paragraph", 0D, "wrapSquare").Replace("FF0000", "0000FF");
        string follower = CellShape(reference, 50D, "paragraph", 5D, wrap);
        using PdfPigDocument pdf = RenderIn(mode, sameParagraph ? Paragraph("TEXT", 240, earlier + follower)
            : Paragraph("FIRST", 240, earlier) + Paragraph("TEXT", 240, follower));
        Assert.Equal(left, RedPath(pdf).GetBoundingRectangle()!.Value.Left, 0.1D);
    }

    // A box that resizes to its text takes the room of its text in the cell, not the height that the file stores.
    [Fact]
    public void SaveAsPdf_CellMakesRoomForAFittedBoxByItsText() {
        static double End(double stored) {
            string box = AnchoredShape(1, 0, stored, "339382", Exact("BOX", 20D), "t").Replace("<a:noAutofit/>", "<a:spAutoFit/>")
                .Replace("relativeFrom=\"page\"><wp:posOffset>" + Emus(200D), "relativeFrom=\"column\"><wp:posOffset>0")
                .Replace("relativeFrom=\"page\"><wp:posOffset>" + Emus(150D), "relativeFrom=\"paragraph\"><wp:posOffset>0")
                .Replace("<wp:wrapNone/>", "<wp:wrapSquare wrapText=\"bothSides\"/>");
            using PdfPigDocument pdf = RenderIn(WordCompatibilityMode.Word2013, ShapeInCell(Paragraph("TEXT", 240, box)));
            return Baseline(pdf, "END");
        }
        Assert.Equal(End(27.2D), End(150D), 0.1D);
    }

    // Headers and footers place the boxes of their cells as the body does, with the number of the page they are on.
    [Fact]
    public void SaveAsPdf_CellBoxesOfHeadersAndFootersStandAsInTheBody() {
        const string field = "<w:p><w:fldSimple w:instr=\" PAGE \"><w:r><w:t>1</w:t></w:r></w:fldSimple></w:p>";
        string Rows(string wrap) => Table(400D, Row(Cell(200D, Paragraph("SIDE", 240)) + Cell(200D, Paragraph("TEXT", 240,
            AnchoredShape(1, 0, 40D, "339382", Paragraph("BOX", 240) + field, "t").Replace(Emus(200D).ToString(), Emus(80D).ToString())
                .Replace("relativeFrom=\"page\"><wp:posOffset>" + Emus(80D), "relativeFrom=\"column\"><wp:posOffset>" + Emus(10D))
                .Replace("relativeFrom=\"page\"><wp:posOffset>" + Emus(150D), "relativeFrom=\"paragraph\"><wp:posOffset>" + Emus(5D))
                .Replace("<wp:wrapNone/>", wrap))))) + "<w:p/>";
        foreach (string wrap in new[] { "<wp:wrapNone/>", "<wp:wrapSquare wrapText=\"bothSides\"/>", "<wp:wrapTopAndBottom/>" }) {
            string body = Paragraph("BODY", 240) + "<w:p><w:r><w:br w:type=\"page\"/></w:r></w:p>" + Paragraph("LAST", 240);
            using PdfPigDocument expected = Render(Rows(wrap)), header = Render(body, header: Rows(wrap)), footer = Render(body, footer: Rows(wrap));
            double[] place = Place(expected, 1);
            foreach (PdfPigDocument pdf in new[] { header, footer }) {
                Assert.Equal(place, Place(pdf, 1));
                Assert.Equal(place, Place(pdf, 2));
            }
        }

        static double[] Place(PdfPigDocument pdf, int number) {
            var page = pdf.GetPage(number);
            var words = page.GetWords().ToList();
            var side = words.Single(word => word.Text == "SIDE").Letters[0].StartBaseLine;
            PdfRectangle fill = Assert.Single(page.Paths, path => path.IsFilled && path.FillColor?.ToRGBValues() is ( > 0.19D and < 0.21D, _, _)).GetBoundingRectangle()!.Value;
            return words.Where(word => word.Text is "TEXT" or "BOX" || word.Text == number.ToString(CultureInfo.InvariantCulture))
                .OrderBy(word => word.Text, StringComparer.Ordinal).Select(word => word.Letters[0].StartBaseLine)
                .Concat(new[] { fill.TopLeft, fill.BottomRight }).SelectMany(point => new[] { Math.Round(point.X - side.X, 1), Math.Round(point.Y - side.Y, 1) }).ToArray();
        }
    }

    // Text also wraps around a picture in a cell of a nested table, and in a cell that holds a table.
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void SaveAsPdf_TextWrapsAroundAPictureBesideANestedTable(bool inNestedCell) {
        string text = Paragraph("BESIDE", 240, AnchoredPicture(60D, 30D, 0D, 0D, "<wp:wrapSquare wrapText=\"bothSides\"/>", 0, "column"));
        string nested = Table(150D, Row(Cell(150D, inNestedCell ? text : Paragraph("NESTED", 240))));
        using PdfPigDocument pdf = RenderIn(WordCompatibilityMode.Word2013, ShapeInCell(nested + (inNestedCell ? Paragraph("LAST", 240) : text)));
        PdfRectangle box = Assert.Single(pdf.GetPage(1).GetImages()).BoundingBox;
        PdfRectangle word = pdf.GetPage(1).GetWords().Single(item => item.Text == "BESIDE").BoundingBox;
        Assert.InRange(word.Left, box.Right, box.Right + 2D);
        Assert.InRange(word.Top, box.Bottom, box.Top);
    }

    // From Word 2013 layout on, the row also holds the distance that text keeps below a wrapped drawing.
    [Theory]
    [InlineData(WordCompatibilityMode.Word2010, 0D)]
    [InlineData(WordCompatibilityMode.Word2013, 9D)]
    public void SaveAsPdf_RowHoldsTheDistanceBelowAWrappedDrawing(WordCompatibilityMode mode, double added) {
        double End(double distance) {
            string shape = CellShape("column", 0D, "paragraph", 0D, "wrapSquare").Replace("distB=\"0\"", $"distB=\"{Emus(distance)}\"");
            using PdfPigDocument pdf = RenderIn(mode, ShapeInCell(Paragraph("TEXT", 240, shape)));
            return Baseline(pdf, "END");
        }
        Assert.Equal(added, End(0D) - End(9D), 0.1D);
    }

    // The borders of a spaced table stand inside its cells, and the content starts one margin past them. A drawing measured
    // from the cell starts where they end.
    [Fact]
    public void SaveAsPdf_DrawingInASpacedTableStartsInsideTheBorder() {
        string borders = "<w:tblCellSpacing w:w=\"40\" w:type=\"dxa\"/><w:tblBorders>" + string.Concat(new[] { "top", "left", "bottom", "right", "insideH", "insideV" }
            .Select(side => $"<w:{side} w:val=\"single\" w:sz=\"48\" w:space=\"0\" w:color=\"000000\"/>")) + "</w:tblBorders>";
        string row = Row(Cell(200D, Paragraph("TEXT", 240, CellShape("page", 0D, "paragraph", 0D, "wrapNone"))));
        using PdfPigDocument pdf = RenderIn(WordCompatibilityMode.Word2013, Table(200D, row, "<w:tblBorders/>").Replace("<w:tblBorders/>", borders) + Paragraph("END", 240));
        double text = pdf.GetPage(1).GetWords().Single(word => word.Text == "TEXT").Letters[0].StartBaseLine.X;
        Assert.Equal(5.4D, text - RedPath(pdf).GetBoundingRectangle()!.Value.Left, 0.1D);
    }
}
