using OfficeIMO.Pdf;
using UglyToad.PdfPig.Content;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

// Content that reaches the end of a page. The text area runs from 36 to 805.9 points below the page's top.
public sealed partial class WordPdfWordLayoutTests {
    private static string Exact(string text, double height, string properties = "", string content = "") =>
        $"<w:p><w:pPr>{properties}<w:spacing w:before=\"0\" w:after=\"0\" w:line=\"{Twips(height)}\" w:lineRule=\"exact\"/></w:pPr>{content}<w:r><w:t>{text}</w:t></w:r></w:p>";

    private static double Below(Page page, string text) =>
        page.Height - Assert.Single(page.GetWords(), word => word.Text == text).Letters[0].StartBaseLine.Y;

    // A floating table placed on the page covers the 400 points of text before it. Word pushes that text below the table when
    // it fits there, and otherwise takes the table to the same place on the next page.
    [Theory]
    [InlineData(200D, 1)]
    [InlineData(500D, 2)]
    public void SaveAsPdf_PageAnchoredTableWithoutRoomForTheTextItCoversMovesToTheNextPage(double height, int page) {
        string text = string.Concat(Enumerable.Range(1, 20).Select(line => Exact("T" + line, 20D)));
        using PdfPigDocument pdf = Render(text + Table(523D, Row(Cell(523D, Exact("CELL", 20D)), height),
            "<w:tblpPr w:vertAnchor=\"page\" w:horzAnchor=\"margin\" w:tblpY=\"2000\"/>") + Exact("ANCHOR", 20D));
        Assert.Contains(pdf.GetPage(1).GetWords(), word => word.Text == "T20");
        Assert.InRange(Below(pdf.GetPage(page), "CELL"), 105D, 125D);
        Assert.Contains(pdf.GetPage(page).GetWords(), word => word.Text == "ANCHOR");
    }

    // A heading is a paragraph: without "keep lines together" it splits at the page end, two lines on each side at least.
    [Fact]
    public void SaveAsPdf_HeadingWithoutKeepLinesSplitsBetweenPages() {
        string lines = string.Concat(Enumerable.Range(1, 3).Select(line => $"<w:r><w:t>H{line}</w:t><w:br/></w:r>"));
        // The filler leaves room for three of the heading's four lines.
        using PdfPigDocument pdf = Render(Exact("FILLER", 700D) +
            Exact("H4", 20D, "<w:pStyle w:val=\"Heading1\"/><w:keepNext w:val=\"0\"/><w:keepLines w:val=\"0\"/>", lines));
        Assert.Equal(2, pdf.NumberOfPages);
        Assert.Equal(new[] { "FILLER", "H1", "H2" }, pdf.GetPage(1).GetWords().Select(word => word.Text));
        Assert.Equal(new[] { "H3", "H4" }, pdf.GetPage(2).GetWords().Select(word => word.Text));
    }

    // Text keeps clear of the height a resizing box needs for its text, not of the height stored before its text grew.
    [Fact]
    public void SaveAsPdf_TextStartsBelowAWrappedBoxFittedToItsText() {
        string content = string.Concat(Enumerable.Range(1, 8).Select(line => Exact("L" + line, 20D)));
        string box = AnchoredShape(1, 0, 40D, "339382", content, "t").Replace("<a:noAutofit/>", "<a:spAutoFit/>")
            .Replace("<wp:wrapNone/>", "<wp:wrapTopAndBottom/>");
        using PdfPigDocument pdf = Render(Exact("FIRST", 20D, content: $"<w:r>{box}</w:r>") +
            string.Concat(Enumerable.Range(1, 8).Select(line => Exact("B" + line, 20D))));
        Page page = pdf.GetPage(1);
        // The box starts at 150 points and holds 160 points of text between its insets of 3.6 points.
        Assert.InRange(Below(page, "L8"), 290D, 315D);
        Assert.True(Below(page, "B4") < 150D);
        Assert.All(Enumerable.Range(1, 8).Select(line => Below(page, "B" + line)), y => Assert.True(y < 150D || y > 317D, $"Text at {y} is on the box."));
        Assert.True(Below(page, "B8") > 317D);
    }

    // Tables inside the cells of a header table keep their columns.
    [Fact]
    public void SaveAsPdf_TableInsideAHeaderTableKeepsItsColumns() {
        string inner = Table(200D, Row(Cell(100D, Exact("LEFT", 20D)) + Cell(100D, Exact("RIGHT", 20D))));
        using PdfPigDocument pdf = Render(Exact("BODY", 20D),
            header: Table(400D, Row(Cell(200D, Exact("TITLE", 20D)) + Cell(200D, inner + Exact("NOTE", 20D)))) + Exact("END", 20D));
        Page page = pdf.GetPage(1);
        Assert.Equal(Below(page, "TITLE"), Below(page, "LEFT"), 0.1D);
        Assert.Equal(Below(page, "LEFT"), Below(page, "RIGHT"), 0.1D);
        Assert.Equal(Below(page, "LEFT") + 20D, Below(page, "NOTE"), 0.1D);
        Assert.True(Below(page, "BODY") > Below(page, "END"));
    }

    // Rows whose first paragraph is kept with the next one move together with the row after them. Other cells do not keep a row.
    [Fact]
    public void SaveAsPdf_TableRowsKeptWithNextMoveWithTheRowAfterThem() {
        string Kept(string text) => Exact(text, 20D, "<w:keepNext/>");
        string rows = Row(Cell(200D, Exact("R1", 20D)) + Cell(200D, Kept("X1"))) + Row(Cell(200D, Kept("R2")) + Cell(200D, Exact("X2", 20D))) +
            Row(Cell(200D, Kept("R3")) + Cell(200D, Exact("X3", 20D))) + Row(Cell(200D, Exact("R4", 20D)) + Cell(200D, Exact("X4", 20D)));
        using PdfPigDocument pdf = Render(Exact("FILLER", 700D) + Table(400D, rows) + Exact("END", 20D));
        Assert.Equal(new[] { "FILLER", "R1", "X1" }, pdf.GetPage(1).GetWords().Select(word => word.Text));
        Assert.Equal(new[] { "R2", "X2", "R3", "X3", "R4", "X4", "END" }, pdf.GetPage(2).GetWords().Select(word => word.Text));
    }

    // The first row's part of a table style decides for that row, over the rest of the style.
    [Theory]
    [InlineData(" w:val=\"0\"", "<w:keepNext/>", 1)]
    [InlineData("", "", 2)]
    public void SaveAsPdf_TableStyleKeepsItsFirstRowWithTheNextOnlyWhenThatRowsPartSaysSo(string firstRow, string table, int page) {
        string styled = Table(400D, Row(Cell(400D, Exact("R1", 20D))) + Row(Cell(400D, Exact("R2", 20D))))
            .Replace("<w:tblPr>", "<w:tblPr><w:tblStyle w:val=\"Kept\"/>").Replace("</w:tblPr>", "<w:tblLook w:val=\"0020\" w:firstRow=\"1\"/></w:tblPr>");
        using PdfPigDocument pdf = Render(Exact("FILLER", 740D) + styled + Exact("END", 20D),
            styles: $"<w:style w:type=\"table\" w:styleId=\"Kept\"><w:name w:val=\"Kept\"/><w:pPr>{table}</w:pPr>" +
                $"<w:tblStylePr w:type=\"firstRow\"><w:pPr><w:keepNext{firstRow}/></w:pPr></w:tblStylePr></w:style>");
        int PageOf(string text) => pdf.GetPages().Single(item => item.GetWords().Any(word => word.Text == text)).Number;
        Assert.Equal(new[] { page, 2 }, new[] { PageOf("R1"), PageOf("R2") });
    }

    // The rows a merged cell spans keep their own height, and the last of them takes what the cell needs beyond them.
    [Fact]
    public void SaveAsPdf_MergedCellGrowsTheLastRowItSpans() {
        string tall = string.Concat(Enumerable.Range(1, 5).Select(line => Exact("M" + line, 20D)));
        const string start = "<w:vMerge w:val=\"restart\"/>", next = "<w:vMerge/>";
        using PdfPigDocument pdf = Render(Table(400D, Row(Cell(200D, tall, start) + Cell(200D, Exact("R1", 20D))) +
            Row(Cell(200D, Exact("", 20D), next) + Cell(200D, Exact("R2", 20D))) +
            Row(Cell(200D, Exact("", 20D), next) + Cell(200D, Exact("R3", 20D)))) + Exact("END", 20D));
        Page page = pdf.GetPage(1);
        Assert.Equal(new[] { 20D, 40D, 100D }, new[] { "R2", "R3", "END" }.Select(text => Math.Round(Below(page, text) - Below(page, "R1"))));
    }

    // A style can move its paragraphs into the margins.
    [Fact]
    public void SaveAsPdf_StyleWithNegativeIndentsReachesIntoTheMargins() {
        using PdfPigDocument pdf = Render(Exact("OUT", 20D, "<w:pStyle w:val=\"Wide\"/>") + Exact("IN", 20D),
            styles: "<w:style w:type=\"paragraph\" w:styleId=\"Wide\"><w:name w:val=\"Wide\"/><w:pPr><w:ind w:left=\"-200\"/></w:pPr></w:style>");
        double Left(string text) => pdf.GetPage(1).GetWords().Single(word => word.Text == text).Letters[0].StartBaseLine.X;
        Assert.Equal(10D, Left("IN") - Left("OUT"), 0.1D);
    }

    // A positioned table inside a cell keeps its columns.
    [Fact]
    public void SaveAsPdf_PositionedTableInsideACellKeepsItsColumns() {
        string inner = Table(200D, Row(Cell(100D, Exact("LEFT", 20D)) + Cell(100D, Exact("RIGHT", 20D))),
            "<w:tblpPr w:vertAnchor=\"text\" w:horzAnchor=\"margin\" w:tblpY=\"1\"/>");
        using PdfPigDocument pdf = Render(Table(400D, Row(Cell(400D, Exact("TITLE", 20D) + inner + Exact("NOTE", 20D)))) + Exact("END", 20D));
        Page page = pdf.GetPage(1);
        Assert.Equal(Below(page, "LEFT"), Below(page, "RIGHT"), 0.1D);
        Assert.Equal(Below(page, "TITLE") + 20D, Below(page, "LEFT"), 1D);
        Assert.True(Below(page, "NOTE") > Below(page, "LEFT") + 15D);
    }

    // A floating table is placed by the outside of its borders, and the text below it stays clear of them.
    [Theory]
    [InlineData("")]
    [InlineData(" w:tblpYSpec=\"bottom\"")]
    public void SaveAsPdf_FloatingTableIsPlacedByTheOutsideOfItsBorders(string alignment) {
        double[] Place(int eighths) {
            string borders = string.Concat(new[] { "top", "bottom" }.Select(side => $"<w:{side} w:val=\"single\" w:sz=\"{eighths}\" w:space=\"0\" w:color=\"000000\"/>"));
            using PdfPigDocument pdf = Render(Table(523D, Row(Cell(523D, Exact("CELL", 20D), $"<w:tcBorders>{borders}</w:tcBorders>")),
                $"<w:tblpPr w:vertAnchor=\"margin\" w:horzAnchor=\"margin\"{(alignment.Length == 0 ? " w:tblpY=\"200\"" : alignment)}/>") +
                string.Concat(Enumerable.Range(1, 3).Select(line => Exact("T" + line, 20D))));
            return new[] { Below(pdf.GetPage(1), "CELL"), Below(pdf.GetPage(1), "T3") };
        }
        double[] thin = Place(8), thick = Place(48);
        // Each border is five points thicker. The rows' own padding takes the inner half.
        double cell = thick[0] - thin[0];
        if (alignment.Length == 0) {
            Assert.Equal(5D, cell, 0.6D);
            Assert.True(thick[1] - thin[1] > 9D, $"The text moved {thick[1] - thin[1]}.");
        } else {
            Assert.InRange(cell, -6D, -2D);
            Assert.Equal(thin[1], thick[1], 0.1D);
        }
    }

    // A cell whose end mark is left out of the row height gives an empty last paragraph no room.
    [Fact]
    public void SaveAsPdf_CellWithHiddenEndMarkLeavesOutItsEmptyLastParagraph() {
        double Next(string properties) {
            using PdfPigDocument pdf = Render(Table(200D, Row(Cell(200D, Exact("CELL", 20D) + "<w:p><w:pPr><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"600\" w:lineRule=\"exact\"/></w:pPr></w:p>", properties))) + Exact("AFTER", 20D));
            return Below(pdf.GetPage(1), "AFTER");
        }
        Assert.Equal(30D, Next("") - Next("<w:hideMark/>"), 0.1D);
    }

    [Fact]
    public void SaveAsPdf_CellWithHiddenEndMarkKeepsAnEquationInItsLastParagraph() {
        using PdfPigDocument pdf = Render(Table(200D, Row(Cell(200D, Exact("CELL", 20D) +
            "<w:p><m:oMath xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\"><m:r><m:t>KeptMath</m:t></m:r></m:oMath></w:p>", "<w:hideMark/>"))) + Exact("AFTER", 20D));
        Assert.Contains("KeptMath", pdf.GetPage(1).Text.Normalize(System.Text.NormalizationForm.FormKC), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_LegacyCheckBoxInsideALinkStaysALink(bool inTable) {
        string linked = "<w:p><w:hyperlink w:anchor=\"Target\"><w:r><w:fldChar w:fldCharType=\"begin\"><w:ffData><w:enabled/><w:checkBox><w:sizeAuto/><w:default w:val=\"0\"/></w:checkBox></w:ffData></w:fldChar></w:r>" +
            "<w:r><w:instrText xml:space=\"preserve\"> FORMCHECKBOX </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:hyperlink></w:p>";
        byte[] bytes = RenderBytes((inTable ? Table(200D, Row(Cell(200D, linked))) : linked) +
            "<w:p><w:bookmarkStart w:id=\"1\" w:name=\"Target\"/><w:r><w:t>END</w:t></w:r><w:bookmarkEnd w:id=\"1\"/></w:p>");
        Assert.Equal("Target", Assert.Single(PdfInspector.Inspect(bytes).LinkAnnotations).DestinationName);
    }

    // A legacy check box is a square as large as a line of its font, not a character of another font.
    [Theory]
    [InlineData(0, 0)]
    [InlineData(1, 2)]
    public void SaveAsPdf_LegacyCheckBoxIsASquareOfTheLineHeight(int ticked, int crossLines) {
        const string properties = "<w:rPr><w:rFonts w:ascii=\"Arial\" w:hAnsi=\"Arial\" w:cs=\"Arial\"/><w:sz w:val=\"40\"/></w:rPr>";
        string Part(string content) => $"<w:r>{properties}{content}</w:r>";
        using PdfPigDocument pdf = Render("<w:p>" + Part("<w:t>A</w:t>") +
            Part($"<w:fldChar w:fldCharType=\"begin\"><w:ffData><w:enabled/><w:checkBox><w:sizeAuto/><w:default w:val=\"{ticked}\"/></w:checkBox></w:ffData></w:fldChar>") +
            Part("<w:instrText xml:space=\"preserve\"> FORMCHECKBOX </w:instrText>") + Part("<w:fldChar w:fldCharType=\"end\"/>") + Part("<w:t>B</w:t>") + "</w:p>");
        Page page = pdf.GetPage(1);
        Letter Find(string text) => Assert.Single(page.Letters, letter => letter.Value == text);
        // Arial's line is 1.15 times its size.
        Assert.Equal(23D, Find("B").StartBaseLine.X - Find("A").EndBaseLine.X, 0.3D);
        var strokes = page.Paths.Where(path => path.IsStroked).Select(path => path.GetBoundingRectangle()!.Value).ToArray();
        Assert.Equal(1 + crossLines, strokes.Length);
        Assert.All(strokes, stroke => { Assert.Equal(stroke.Width, stroke.Height, 0.1D); Assert.InRange(stroke.Width, 19D, 23D); });
    }
}
