using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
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

    private static double Baseline(UglyToad.PdfPig.Content.Page page, string text) =>
        Assert.Single(page.GetWords(), word => word.Text == text).Letters[0].StartBaseLine.Y;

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

    // The first-line indent counts from where the free room beside a picture starts; a hanging one goes back only as far as that.
    // Before Word 2013 layout, a hanging first line keeps the indent that it has beside the margin.
    [Theory]
    [InlineData("w:firstLine=\"720\"", 36D)]
    [InlineData("w:left=\"720\" w:hanging=\"720\"", 0D)]
    [InlineData("w:left=\"720\" w:hanging=\"360\"", 0D)]
    [InlineData("w:left=\"720\" w:hanging=\"360\"", 18D, WordCompatibilityMode.Word2010)]
    public void SaveAsPdf_FirstLineIndentCountsFromThePicture(string indent, double expected, WordCompatibilityMode mode = WordCompatibilityMode.Word2013) {
        using PdfPigDocument pdf = RenderIn(mode, Paragraph("TOP", 240, AnchoredPicture(150D, 100D, 0D, 0D, "<wp:wrapSquare wrapText=\"bothSides\"/>", 0)) +
            Paragraph("NEXT", 240).Replace("</w:pPr>", $"<w:ind {indent}/></w:pPr>"));
        var words = pdf.GetPage(1).GetWords().ToList();
        double Left(string text) => Assert.Single(words, word => word.Text == text).Letters[0].StartBaseLine.X;
        Assert.Equal(expected, Left("NEXT") - Left("TOP"), 1);
    }

    // A turned shape takes the room of its turned frame: 40 points wide and 200 points high here.
    [Fact]
    public void SaveAsPdf_TextWrapsAroundATurnedShape() {
        string shape = AnchoredShape("rect", 200D, 40D, " rot=\"5400000\"").Replace("<wp:wrapNone/>", WrapSquare);
        using PdfPigDocument pdf = Render(Paragraph(string.Join(" ", Enumerable.Repeat("word", 600)), 240, shape));
        var page = pdf.GetPage(1);
        var box = RedPath(pdf).GetBoundingRectangle()!.Value;
        Assert.Equal((180D, 220D), (Math.Round(box.Left), Math.Round(box.Right)));
        var words = page.GetWords().Select(word => word.BoundingBox).ToList();
        Assert.DoesNotContain(words, word => word.Right > box.Left && word.Left < box.Right && word.Top > box.Bottom && word.Bottom < box.Top);
        // The room that the frame would take without the turn holds text beside the shape.
        Assert.Contains(words, word => word.Left > 110D && word.Right < box.Left && word.Top < page.Height - 155D && word.Bottom > page.Height - 185D);
        Assert.Contains(words, word => word.Left > box.Right && word.Right < 290D && word.Top < page.Height - 155D && word.Bottom > page.Height - 185D);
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

    // The footer already shows its page number, however deep the content control that holds it, so no other one is added.
    [Theory]
    [InlineData(1)]
    [InlineData(2)]
    [InlineData(4)]
    public void SaveAsPdf_PageNumberInNestedControlsIsNotRepeated(int depth) {
        string footer = "<w:p><w:r><w:t xml:space=\"preserve\">SHEET </w:t></w:r><w:fldSimple w:instr=\" PAGE \"><w:r><w:t>1</w:t></w:r></w:fldSimple></w:p>";
        for (int level = 0; level < depth; level++) footer = "<w:sdt><w:sdtContent>" + footer + "</w:sdtContent></w:sdt>";
        using WordDocument document = Load(Paragraph("BODY", 240), Paragraph("HEAD", 240), footer);
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = true })
            .ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        Assert.Equal(new[] { "HEAD", "BODY", "SHEET", "1" }, pdf.GetPage(1).GetWords().Select(word => word.Text));
    }

    // Below the picture there is room for the text but not for its footnote as well. No page has more room, so the page is laid
    // out over the picture: the text starts at its top, the next paragraph follows it and the note stands at the page's end.
    [Theory]
    [InlineData("text")]
    [InlineData("spaced text")]
    [InlineData("heading")]
    [InlineData("table")]
    public void SaveAsPdf_FootnoteWithoutRoomBelowAHeaderPictureStaysWithItsText(string kind) {
        string noted = Paragraph("NOTED", 240);
        if (kind == "spaced text") noted = noted.Replace("w:before=\"0\"", "w:before=\"240\"");
        if (kind == "heading") noted = noted.Replace("<w:spacing", "<w:pStyle w:val=\"Heading1\"/><w:spacing");
        using WordDocument document = Load((kind == "table" ? Table(400D, Row(Cell(400D, noted))) : noted) + Paragraph("END", 240),
            Paragraph("HEAD", 240, AnchoredPicture(530D, 740D, 0D, 20D, "<wp:wrapSquare wrapText=\"bothSides\"/>", 0)));
        WordParagraph source = kind == "table" ? document.Tables[0].Rows[0].Cells[0].Paragraphs[0] : document.Paragraphs[0];
        source.AddFootnote("NOTE");
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false })
            .ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        Assert.True(Baseline(pdf.GetPage(1), "NOTED") > 750D);
        Assert.InRange(Baseline(pdf.GetPage(1), "NOTE"), 36D, 60D);
        Assert.InRange(Baseline(pdf.GetPage(1), "END"), 700D, Baseline(pdf.GetPage(1), "NOTED") - 5D);
        Assert.Equal(1, pdf.NumberOfPages);
    }

    // The space before the first paragraph leads into a picture that starts lower on the page. The text still goes below it.
    [Fact]
    public void SaveAsPdf_SpaceThatLeadsIntoALowerHeaderPictureIsKept() {
        using PdfPigDocument pdf = Render(Paragraph("FIRST", 240).Replace("w:before=\"0\"", "w:before=\"2400\""),
            Paragraph("HEAD", 240, AnchoredPicture(530D, 100D, 0D, 100D, "<wp:wrapSquare wrapText=\"bothSides\"/>", 0)));
        var page = pdf.GetPage(1);
        Assert.True(Baseline(page, "FIRST") < Assert.Single(page.GetImages()).BoundingBox.Bottom);
    }

    // The picture reaches past the bottom of every page. Word still puts one line on each of them, at its end.
    [Theory]
    [InlineData("text")]
    [InlineData("spaced text")]
    [InlineData("table")]
    [InlineData("kept panel")]
    public void SaveAsPdf_HeaderPictureThatReachesThePageEndLeavesALineOnEachPage(string kind) {
        string middle = Paragraph("MIDDLE", 240), first = Paragraph("FIRST", 240);
        if (kind == "spaced text") first = first.Replace("w:before=\"0\"", "w:before=\"240\"");
        if (kind == "table") middle = Table(400D, Row(Cell(400D, middle)));
        if (kind == "kept panel") first = first.Replace("<w:pPr>", "<w:pPr><w:keepNext/><w:keepLines/><w:pBdr><w:top w:val=\"single\" w:sz=\"8\" w:space=\"1\"/>" +
            "<w:bottom w:val=\"single\" w:sz=\"8\" w:space=\"1\"/></w:pBdr>");
        using PdfPigDocument pdf = Render(first + middle + Paragraph("END", 240),
            Paragraph("HEAD", 240, AnchoredPicture(530D, 800D, 0D, 20D, "<wp:wrapSquare wrapText=\"bothSides\"/>", 0)));
        Assert.Equal(3, pdf.NumberOfPages);
        Assert.InRange(Baseline(pdf.GetPage(1), "FIRST"), 36D, 36D + 16D);
        Assert.Contains(pdf.GetPage(2).GetWords(), word => word.Text == "MIDDLE");
        if (kind != "table") Assert.InRange(Baseline(pdf.GetPage(2), "MIDDLE"), 36D, 36D + 12D);
        Assert.InRange(Baseline(pdf.GetPage(3), "END"), 36D, 36D + 12D);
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

    // Text follows the outline of a tight wrap, but a table stays clear of the outline's whole bounds. As in Word, the part
    // of the picture outside them does not count: these end 112.5 points from the margin, and the picture 150 points from it.
    [Theory]
    [InlineData(200D, false)]
    [InlineData(390D, false)]
    [InlineData(420D, true)]
    public void SaveAsPdf_TableStaysClearOfTheBoundsOfATightOutline(double width, bool below) {
        const string triangle = "<wp:wrapTight wrapText=\"bothSides\"><wp:wrapPolygon edited=\"0\"><wp:start x=\"10800\" y=\"0\"/>" +
            "<wp:lineTo x=\"5400\" y=\"21600\"/><wp:lineTo x=\"16200\" y=\"21600\"/><wp:lineTo x=\"10800\" y=\"0\"/></wp:wrapPolygon></wp:wrapTight>";
        using PdfPigDocument pdf = Render(Table(width, Row(Cell(width, Paragraph("CELL", 240)))) + Paragraph("END", 240),
            Paragraph("HEAD", 240, AnchoredPicture(150D, 100D, 0D, 20D, triangle, 0)));
        var page = pdf.GetPage(1);
        var picture = Assert.Single(page.GetImages()).BoundingBox;
        var cell = Assert.Single(page.GetWords(), word => word.Text == "CELL").BoundingBox;
        if (below) Assert.True(cell.Top < picture.Bottom, $"The cell starts at {cell.Top}, the picture ends at {picture.Bottom}.");
        else Assert.InRange(cell.Left, 36D + 112.5D, 36D + 112.5D + 8D);
    }

    // Only the top of this picture is in its outline, and it stays above the body, so the body does not move although the picture reaches it.
    [Fact]
    public void SaveAsPdf_TightOutlineAboveTheBodyLeavesItInPlace() {
        const string top = "<wp:wrapTight wrapText=\"bothSides\"><wp:wrapPolygon edited=\"0\"><wp:start x=\"0\" y=\"0\"/><wp:lineTo x=\"0\" y=\"3000\"/>" +
            "<wp:lineTo x=\"21600\" y=\"3000\"/><wp:lineTo x=\"21600\" y=\"0\"/><wp:lineTo x=\"0\" y=\"0\"/></wp:wrapPolygon></wp:wrapTight>";
        string body = Table(420D, Row(Cell(420D, Paragraph("CELL", 240)))) + Paragraph("END", 240);
        using PdfPigDocument with = Render(body, Paragraph("HEAD", 240, AnchoredPicture(150D, 100D, 0D, 0D, top, 0)));
        using PdfPigDocument without = Render(body, Paragraph("HEAD", 240));
        Assert.Equal(Baseline(without, "CELL"), Baseline(with, "CELL"), 2);
        Assert.Equal(Baseline(without, "END"), Baseline(with, "END"), 2);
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

    // A box that leaves this much of the text's width free on its left. Its own paragraph starts at the top of the page.
    private static string BoxBesideGap(double gap, double height, double textWidth = 523.3D) => AnchoredShape("rect", textWidth - gap, height)
        .Replace($"<wp:positionH relativeFrom=\"page\"><wp:posOffset>{Emus(100D)}", $"<wp:positionH relativeFrom=\"column\"><wp:posOffset>{Emus(gap)}")
        .Replace($"<wp:positionV relativeFrom=\"page\"><wp:posOffset>{Emus(150D)}", "<wp:positionV relativeFrom=\"paragraph\"><wp:posOffset>0")
        .Replace("<wp:wrapNone/>", "<wp:wrapSquare wrapText=\"bothSides\"/>");

    // A line that a wrap outline leaves no room for moves down in steps of its own height. A plain box lets it start right below.
    [Theory]
    [InlineData(true, 20D)]
    [InlineData(true, 40D)]
    [InlineData(false, 40D)]
    public void SaveAsPdf_LineStepsDownAWrapOutline(bool outline, double height) {
        string box = BoxBesideGap(0D, height);
        if (outline) box = box.Replace("<wp:wrapSquare wrapText=\"bothSides\"/>", "<wp:wrapThrough wrapText=\"bothSides\"><wp:wrapPolygon edited=\"0\"><wp:start x=\"0\" y=\"0\"/>" +
            "<wp:lineTo x=\"0\" y=\"21600\"/><wp:lineTo x=\"21600\" y=\"21600\"/><wp:lineTo x=\"21600\" y=\"0\"/><wp:lineTo x=\"0\" y=\"0\"/></wp:wrapPolygon></wp:wrapThrough>");
        using PdfPigDocument plain = Render(Paragraph("FIRST", 240) + Paragraph("SECOND", 240));
        using PdfPigDocument pdf = Render(Paragraph("FIRST", 240, box) + Paragraph("SECOND", 240));
        double line = Baseline(plain, "FIRST") - Baseline(plain, "SECOND");
        Assert.Equal(outline ? Math.Ceiling(height / line) * line : height, Baseline(plain, "FIRST") - Baseline(pdf, "FIRST"), 0.1D);
    }

    // An empty paragraph keeps its line beside the drawing it anchors, like a word does, where a quarter of an inch is free.
    [Theory]
    [InlineData(17.5D, false)]
    [InlineData(18.5D, true)]
    [InlineData(60D, true)]
    public void SaveAsPdf_EmptyLineNeedsAQuarterInchBesideItsDrawing(double gap, bool used) {
        using PdfPigDocument plain = Render(Paragraph("FIRST", 240) + Paragraph("INCOMPREHENSIBLE", 240));
        using PdfPigDocument pdf = Render(Paragraph(null, 240, BoxBesideGap(gap, 50D)) + Paragraph("INCOMPREHENSIBLE", 240));
        double line = Baseline(plain, "FIRST") - Baseline(plain, "INCOMPREHENSIBLE");
        Assert.Equal(used ? 50D : 50D + line, Baseline(plain, "FIRST") - Baseline(pdf, "INCOMPREHENSIBLE"), 0.1D);
    }

    // In the only room beside a drawing, documents of Word 2010 and before break a word that is wider than the room. Later ones
    // start it below the drawing. Between two rooms a line of the older ones moves down in steps of its own height.
    [Theory]
    [InlineData(WordCompatibilityMode.Word2010, false, "WIDE", 0D)]
    [InlineData(WordCompatibilityMode.Word2010, false, "a WIDE", 0D)]
    [InlineData(WordCompatibilityMode.Word2010, true, "WIDE", 0D)]
    [InlineData(WordCompatibilityMode.Word2013, false, "WIDE", 50D)]
    [InlineData(WordCompatibilityMode.Word2013, true, "WIDE", 50D)]
    public void SaveAsPdf_OlderDocumentsBreakWordsBesideADrawing(WordCompatibilityMode mode, bool inCell, string text, double down) {
        const string wide = "INCOMPREHENSIBILITIES";
        // The content of the cell is 189.2 points wide.
        string box = BoxBesideGap(40D, 50D, inCell ? 189.2D : 523.3D);
        using PdfPigDocument pdf = RenderIn(mode, inCell ? ShapeInCell(Paragraph(text.Replace("WIDE", wide), 240, box)) : Paragraph(text.Replace("WIDE", wide), 240, box));
        using PdfPigDocument plain = RenderIn(mode, inCell ? ShapeInCell(Paragraph("FIRST", 240) + Paragraph("SECOND", 240)) : Paragraph("FIRST", 240) + Paragraph("SECOND", 240));
        double first = Baseline(plain, "FIRST"), line = first - Baseline(plain, "SECOND");
        var letters = pdf.GetPage(1).Letters.Where(letter => letter.Value == "I" && letter.StartBaseLine.X > (inCell ? 130D : 0D)).ToList();
        Assert.Equal(first - down - (text.StartsWith("a", StringComparison.Ordinal) ? line : 0D), letters.Max(letter => letter.StartBaseLine.Y), 0.1D);
        Assert.Equal(down > 0D, pdf.GetPage(1).GetWords().Any(word => word.Text == wide));
    }

    [Theory]
    [InlineData(WordCompatibilityMode.Word2010, true)]
    [InlineData(WordCompatibilityMode.Word2013, false)]
    public void SaveAsPdf_OlderLinesStepDownBetweenTwoRooms(WordCompatibilityMode mode, bool steps) {
        string box = BoxBesideGap(40D, 50D, 483.3D);
        using PdfPigDocument pdf = RenderIn(mode, Paragraph("INCOMPREHENSIBILITIES", 240, box));
        using PdfPigDocument plain = RenderIn(mode, Paragraph("FIRST", 240) + Paragraph("SECOND", 240));
        double line = Baseline(plain, "FIRST") - Baseline(plain, "SECOND");
        Assert.Equal(steps ? Math.Ceiling(50D / line) * line : 50D, Baseline(plain, "FIRST") - Baseline(pdf, "INCOMPREHENSIBILITIES"), 0.1D);
    }

    // Some producers write measurements with decimals. Word uses their whole part.
    [Fact]
    public void SaveAsPdf_ReadsIndentsAndSpacingWithDecimals() {
        static string Indented(string left, string before) => Paragraph("TEXT", 240)
            .Replace("w:before=\"0\"", $"w:before=\"{before}\"").Replace("</w:pPr>", $"<w:ind w:left=\"{left}\" w:firstLine=\"{left}\"/></w:pPr>");
        using PdfPigDocument whole = Render(Paragraph("FIRST", 240) + Indented("400", "200"));
        using PdfPigDocument decimals = Render(Paragraph("FIRST", 240) + Indented("400.99998474121094", "200.5"));
        Assert.Equal(Baseline(whole, "TEXT"), Baseline(decimals, "TEXT"), 0.01D);
        double Left(PdfPigDocument pdf) => pdf.GetPage(1).GetWords().Single(word => word.Text == "TEXT").Letters[0].StartBaseLine.X;
        Assert.Equal(76D, Left(whole), 0.1D);
        Assert.Equal(Left(whole), Left(decimals), 0.01D);
    }

    // Text before a drawing leaves open on which line the drawing stands, also when the drawing is a tracked insertion.
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_TextBeforeAnInsertedDrawingKeepsItAtTheColumn(bool inserted) {
        string earlier = CellShape("margin", 0D, "paragraph", 0D, "wrapSquare").Replace("FF0000", "0000FF");
        string run = "<w:r>" + CellShape("column", 50D, "paragraph", 5D, "wrapNone") + "</w:r>";
        if (inserted) run = "<w:ins w:id=\"1\" w:author=\"A\" w:date=\"2024-01-01T00:00:00Z\">" + run + "</w:ins>";
        using PdfPigDocument pdf = RenderIn(WordCompatibilityMode.Word2010, Paragraph("FIRST", 240, earlier) + Paragraph("TEXT", 240).Replace("</w:p>", run + "</w:p>"));
        Assert.Equal(86D, RedPath(pdf).GetBoundingRectangle()!.Value.Left, 0.1D);
    }
}
