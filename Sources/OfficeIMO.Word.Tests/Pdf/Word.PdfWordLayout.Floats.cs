using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

// Floating tables, wrapped header pictures and footer stories.
public sealed partial class WordPdfWordLayoutTests {
    // Word keeps an empty line beside a floating table only when a quarter inch is free there.
    [Theory]
    [InlineData(10D, true)]
    [InlineData(17D, true)]
    [InlineData(22D, false)]
    [InlineData(60D, false)]
    public void SaveAsPdf_EmptyLineGoesBelowAFloatingTableThatLeavesNoRoom(double free, bool below) {
        double width = 523.3D - free;
        string floating = Table(width, Row(Cell(width, Paragraph("FLOAT", 240))),
            "<w:tblpPr w:leftFromText=\"0\" w:rightFromText=\"0\" w:vertAnchor=\"text\" w:horzAnchor=\"margin\" w:tblpX=\"0\" w:tblpY=\"1\"/>");
        string last = Table(523.3D, Row(Cell(523.3D, Paragraph("BOTTOM", 240)))) + Paragraph("END", 240);
        using PdfPigDocument with = Render(Paragraph("TOP", 240) + floating + Paragraph(null, 240) + last);
        using PdfPigDocument without = Render(Paragraph("TOP", 240) + floating + last);
        double moved = Baseline(without, "BOTTOM") - Baseline(with, "BOTTOM");
        if (below) Assert.InRange(moved, 10D, 20D);
        else Assert.InRange(moved, -0.1D, 2D);
    }

    // A wrapping header picture that reaches into the body pushes the body's text and tables, in front of the text or behind it.
    [Theory]
    [InlineData(false, 0)]
    [InlineData(true, 0)]
    [InlineData(false, 1)]
    [InlineData(true, 1)]
    public void SaveAsPdf_HeaderPictureMovesTheBody(bool table, int behind) {
        string body = table ? Table(400D, Row(Cell(400D, Paragraph("BODY", 240)))) + Paragraph("END", 240) : Paragraph("BODY", 240);
        using PdfPigDocument pdf = Render(body, Paragraph("HEAD", 240, AnchoredPicture(500D, 100D, 0D, 20D, "<wp:wrapSquare wrapText=\"bothSides\"/>", behind)));
        var page = pdf.GetPage(1);
        double pictureBottom = page.Height - Assert.Single(page.GetImages()).BoundingBox.Bottom;
        double bodyTop = page.Height - Assert.Single(page.GetWords(), word => word.Text == "BODY").BoundingBox.Top;
        Assert.InRange(bodyTop - pictureBottom, 0D, 12D);
    }

    // A table that fits beside a wrapping picture moves to its right and keeps its height on the page.
    [Fact]
    public void SaveAsPdf_NarrowTableStaysBesideAPicture() {
        using PdfPigDocument pdf = Render(Paragraph("TOP", 240, AnchoredPicture(150D, 100D, 0D, 20D, "<wp:wrapSquare wrapText=\"bothSides\"/>", 0)) +
            Paragraph("NEXT", 240) + Table(200D, Row(Cell(200D, Paragraph("CELL", 240)))) + Paragraph("END", 240));
        var page = pdf.GetPage(1);
        var picture = Assert.Single(page.GetImages()).BoundingBox;
        var cell = Assert.Single(page.GetWords(), word => word.Text == "CELL").BoundingBox;
        Assert.True(cell.Left > picture.Right, $"The cell starts at {cell.Left}, the picture ends at {picture.Right}.");
        Assert.True(cell.Bottom > picture.Bottom);
    }

    // The text stops above a wrapping footer picture on every page, also when it is kept with the next paragraph.
    [Fact]
    public void SaveAsPdf_FooterPictureEndsTheTextAboveItOnEveryPage() {
        string Lines(string name, int count, bool keep = false) => string.Concat(Enumerable.Range(0, count)
            .Select(line => Paragraph(name + line, 240).Replace("<w:spacing", (keep ? "<w:keepNext/>" : null) + "<w:spacing")));
        using PdfPigDocument pdf = Render(Lines("BODY", 48) + Lines("KEPT", 6, keep: true) + Lines("NEXT", 60),
            footer: Paragraph("FOOT", 240, AnchoredPicture(523D, 90D, 0D, -60D, "<wp:wrapSquare wrapText=\"bothSides\"/>", 1)));
        int lines = 0;
        foreach (var page in pdf.GetPages()) {
            double pictureTop = Assert.Single(page.GetImages()).BoundingBox.Top;
            var words = page.GetWords().Where(word => word.Text != "FOOT").ToList();
            Assert.All(words, word => Assert.True(word.BoundingBox.Bottom > pictureTop - 1D, $"{word.Text} is over the picture."));
            lines += words.Count;
        }
        Assert.Equal(114, lines);
        // The kept lines do not fit above the picture of the first page, so they start the second one together.
        Assert.DoesNotContain(pdf.GetPage(1).GetWords(), word => word.Text.StartsWith("KEPT", StringComparison.Ordinal));
        Assert.Equal(6, pdf.GetPage(2).GetWords().Count(word => word.Text.StartsWith("KEPT", StringComparison.Ordinal)));
    }

    // A bookmark, comment or similar range that ends between two paragraphs of a footer leaves the footer's formatting alone.
    [Theory]
    [InlineData("bookmark")]
    [InlineData("commentRange")]
    [InlineData("perm")]
    [InlineData("moveToRange")]
    [InlineData("bookmark", true)]
    public void SaveAsPdf_FooterRangeMarkerKeepsTheTextColor(string marker, bool inControl = false) {
        string footer =
            $"<w:p><w:{marker}Start w:id=\"1\"{(marker == "bookmark" || marker == "moveToRange" ? " w:name=\"mark\"" : null)}/>" +
            "<w:r><w:rPr><w:color w:val=\"FF0000\"/></w:rPr><w:t>COLORED</w:t></w:r></w:p>" +
            $"<w:{marker}End w:id=\"1\"/>" + Paragraph("LAST", 240);
        if (inControl) footer = "<w:sdt><w:sdtContent>" + footer + "</w:sdtContent></w:sdt>";
        using PdfPigDocument pdf = Render(Paragraph("BODY", 240), Paragraph("HEAD", 240), footer);
        var word = Assert.Single(pdf.GetPage(1).GetWords(), word => word.Text == "COLORED");
        Assert.Equal((1D, 0D, 0D), word.Letters[0].Color.ToRGBValues());
    }

    // A table takes the room beside a wrapping picture with its own alignment, and goes below when the text may not use that side.
    [Theory]
    [InlineData("left", "bothSides", 195D)]
    [InlineData("center", "bothSides", 277D)]
    [InlineData("right", "bothSides", 359D)]
    [InlineData("left", "right", 195D)]
    [InlineData("left", "largest", 195D)]
    [InlineData("left", "left", 36D)]
    public void SaveAsPdf_TableIsAlignedInTheRoomBesideAPicture(string alignment, string side, double expected) {
        string table = Table(200D, Row(Cell(200D, Paragraph("CELL", 240)))).Replace("<w:tblLayout", $"<w:jc w:val=\"{alignment}\"/><w:tblLayout");
        string picture = AnchoredPicture(150D, 100D, 0D, 20D, $"<wp:wrapSquare wrapText=\"{side}\"/>", 0)
            .Replace("distL=\"0\" distR=\"0\" simplePos", "distL=\"114300\" distR=\"114300\" simplePos");
        using PdfPigDocument pdf = Render(Paragraph("TOP", 240, picture) + Paragraph("NEXT", 240) + table + Paragraph("END", 240));
        var page = pdf.GetPage(1);
        var cell = Assert.Single(page.GetWords(), word => word.Text == "CELL").BoundingBox;
        Assert.InRange(cell.Left, expected - 1D, expected + 7D);
        Assert.Equal(side == "left", cell.Top < Assert.Single(page.GetImages()).BoundingBox.Bottom);
    }

    // The table keeps its indent beside the picture, and goes below when the room does not hold both.
    [Theory]
    [InlineData(200D, 30D, 216D, false)]
    [InlineData(200D, -20D, 166D, false)]
    [InlineData(340D, 30D, 216D, false)]
    [InlineData(350D, 30D, 66D, true)]
    public void SaveAsPdf_IndentedTableKeepsItsIndentBesideAPicture(double width, double indent, double expected, bool below) {
        string table = Table(width, Row(Cell(width, Paragraph("CELL", 240))))
            .Replace("<w:tblLayout", $"<w:tblInd w:w=\"{indent * 20D}\" w:type=\"dxa\"/><w:tblLayout");
        using PdfPigDocument pdf = Render(table + Paragraph("END", 240),
            Paragraph("HEAD", 240, AnchoredPicture(150D, 100D, 0D, 20D, "<wp:wrapSquare wrapText=\"bothSides\"/>", 0)));
        var page = pdf.GetPage(1);
        var cell = Assert.Single(page.GetWords(), word => word.Text == "CELL").BoundingBox;
        Assert.InRange(cell.Left, expected - 1D, expected + 7D);
        Assert.Equal(below, cell.Top < Assert.Single(page.GetImages()).BoundingBox.Bottom);
    }

    // Text follows the outline of a tight wrap, but a table stays clear of the picture's whole box.
    [Theory]
    [InlineData(200D, false)]
    [InlineData(390D, true)]
    public void SaveAsPdf_TableStaysClearOfTheWholeBoxOfATightPicture(double width, bool below) {
        const string triangle = "<wp:wrapTight wrapText=\"bothSides\"><wp:wrapPolygon edited=\"0\"><wp:start x=\"10800\" y=\"0\"/>" +
            "<wp:lineTo x=\"5400\" y=\"21600\"/><wp:lineTo x=\"16200\" y=\"21600\"/><wp:lineTo x=\"10800\" y=\"0\"/></wp:wrapPolygon></wp:wrapTight>";
        using PdfPigDocument pdf = Render(Table(width, Row(Cell(width, Paragraph("CELL", 240)))) + Paragraph("END", 240),
            Paragraph("HEAD", 240, AnchoredPicture(150D, 100D, 0D, 20D, triangle, 0)));
        var page = pdf.GetPage(1);
        var picture = Assert.Single(page.GetImages()).BoundingBox;
        var cell = Assert.Single(page.GetWords(), word => word.Text == "CELL").BoundingBox;
        if (below) Assert.True(cell.Top < picture.Bottom, $"The cell starts at {cell.Top}, the picture ends at {picture.Bottom}.");
        else Assert.True(cell.Left > picture.Right, $"The cell starts at {cell.Left}, the picture ends at {picture.Right}.");
    }

    // The header picture is on every page, so a table that continues starts below it each time.
    [Fact]
    public void SaveAsPdf_HeaderPictureMovesTheTableOnEveryPage() {
        string rows = string.Concat(Enumerable.Range(0, 60).Select(row => Row(Cell(400D, Paragraph("ROW" + row, 360)))));
        using PdfPigDocument pdf = Render(Table(400D, rows) + Paragraph("END", 240),
            Paragraph("HEAD", 240, AnchoredPicture(500D, 100D, 0D, 20D, "<wp:wrapSquare wrapText=\"bothSides\"/>", 0)));
        Assert.True(pdf.NumberOfPages > 1);
        Assert.Equal(60, pdf.GetPages().Sum(page => page.GetWords().Count(word => word.Text.StartsWith("ROW", StringComparison.Ordinal))));
        foreach (var page in pdf.GetPages())
            Assert.All(page.GetWords().Where(word => word.Text.StartsWith("ROW", StringComparison.Ordinal)),
                word => Assert.True(word.BoundingBox.Top < Assert.Single(page.GetImages()).BoundingBox.Bottom));
    }

    // Below the picture is the top of the page for the table: neither a page break on its first row nor
    // the rule that keeps it with the next paragraph leaves an empty page behind.
    [Fact]
    public void SaveAsPdf_TableBelowAHeaderPictureLeavesNoEmptyPage() {
        string table = Table(400D, Row(Cell(400D, Paragraph("CELL", 240).Replace("<w:spacing", "<w:keepNext/><w:pageBreakBefore/><w:spacing"))));
        using PdfPigDocument pdf = Render(table + Paragraph("END", 240),
            Paragraph("HEAD", 240, AnchoredPicture(500D, 100D, 0D, 20D, "<wp:wrapSquare wrapText=\"bothSides\"/>", 0)));
        Assert.Contains(pdf.GetPage(1).GetWords(), word => word.Text == "CELL");
        Assert.Equal(1, pdf.NumberOfPages);
    }

    // A picture that covers the page leaves no room below it, so the row keeps its place instead of moving to a new page forever.
    [Fact]
    public void SaveAsPdf_HeaderPictureThatCoversThePageKeepsTheTable() {
        using PdfPigDocument pdf = Render(Table(400D, Row(Cell(400D, Paragraph("CELL", 240)))) + Paragraph("END", 240),
            Paragraph("HEAD", 240, AnchoredPicture(400D, 760D, 0D, 20D, "<wp:wrapSquare wrapText=\"bothSides\"/>", 1)));
        Assert.Contains(pdf.GetPage(1).GetWords(), word => word.Text == "CELL");
    }

    // A table that holds another table is laid out by a separate path, which goes below the picture too.
    [Fact]
    public void SaveAsPdf_HeaderPictureMovesATableThatHoldsATable() {
        string inner = Table(150D, Row(Cell(150D, Paragraph("INNER", 240))));
        using PdfPigDocument pdf = Render(Table(400D, Row(Cell(400D, Paragraph("OUTER", 240) + inner + Paragraph("AFTER", 240)))) + Paragraph("END", 240),
            Paragraph("HEAD", 240, AnchoredPicture(500D, 100D, 0D, 20D, "<wp:wrapSquare wrapText=\"bothSides\"/>", 0)));
        var page = pdf.GetPage(1);
        double pictureBottom = Assert.Single(page.GetImages()).BoundingBox.Bottom;
        foreach (string text in new[] { "OUTER", "INNER", "AFTER" })
            Assert.True(Assert.Single(page.GetWords(), word => word.Text == text).BoundingBox.Top < pictureBottom);
    }

    // Below the picture there is room for a row but not for its repeated heading as well. Every page has the same picture,
    // so the row takes the top of the next page instead of looking for a better one forever.
    [Fact]
    public void SaveAsPdf_RowThatNeedsTheRoomOfAHeaderPictureStaysOnThePage() {
        string Tall(string text, double height, string properties) =>
            $"<w:tr><w:trPr>{properties}<w:trHeight w:val=\"{Twips(height)}\" w:hRule=\"atLeast\"/></w:trPr>" + Cell(400D, Paragraph(text, 240) +
                Table(150D, Row(Cell(150D, Paragraph("IN" + text, 240)))) + Paragraph(null, 240)) + "</w:tr>";
        using PdfPigDocument pdf = Render(
            Table(400D, Tall("HEADING", 150D, "<w:tblHeader/>") + Tall("FIRST", 300D, "<w:cantSplit/>") + Tall("SECOND", 300D, "<w:cantSplit/>")) +
                Paragraph("END", 240),
            Paragraph("HEAD", 240, AnchoredPicture(500D, 350D, 0D, 20D, "<wp:wrapSquare wrapText=\"bothSides\"/>", 0)));
        string[] words = pdf.GetPages().SelectMany(page => page.GetWords()).Select(word => word.Text).ToArray();
        Assert.All(new[] { "FIRST", "SECOND", "END" }, text => Assert.Contains(text, words));
    }

    // A header that holds both a wrapped picture and a table still renders.
    [Fact]
    public void SaveAsPdf_HeaderKeepsATableUnderItsOwnPicture() {
        using PdfPigDocument pdf = Render(Paragraph("BODY", 240),
            Paragraph("HEAD", 240, AnchoredPicture(500D, 60D, 0D, 20D, "<wp:wrapSquare wrapText=\"bothSides\"/>", 0)) +
            Table(400D, Row(Cell(400D, Paragraph("CELL", 240)))) + Paragraph("LAST", 240));
        string[] words = pdf.GetPage(1).GetWords().Select(word => word.Text).ToArray();
        Assert.All(new[] { "HEAD", "CELL", "LAST", "BODY" }, text => Assert.Contains(text, words));
    }

    // A logo that stays in the header does not touch the body.
    [Fact]
    public void SaveAsPdf_HeaderPictureAboveTheBodyLeavesItInPlace() {
        string body = Table(400D, Row(Cell(400D, Paragraph("CELL", 240)))) + Paragraph("END", 240);
        using PdfPigDocument with = Render(body, Paragraph("HEAD", 240, AnchoredPicture(300D, 14D, 0D, 0D, "<wp:wrapSquare wrapText=\"bothSides\"/>", 0)));
        using PdfPigDocument without = Render(body, Paragraph("HEAD", 240));
        Assert.Equal(Baseline(without, "CELL"), Baseline(with, "CELL"), 2);
        Assert.Equal(Baseline(without, "END"), Baseline(with, "END"), 2);
    }
}
