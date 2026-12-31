using OfficeIMO.Pdf;
using UglyToad.PdfPig.Content;
using UglyToad.PdfPig.Core;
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
    [InlineData(200D, 1, false)]
    [InlineData(500D, 2, false)]
    [InlineData(500D, 2, true)]
    public void SaveAsPdf_PageAnchoredTableWithoutRoomForTheTextItCoversMovesToTheNextPage(double height, int page, bool nested) {
        string text = string.Concat(Enumerable.Range(1, 20).Select(line => Exact("T" + line, 20D)));
        using PdfPigDocument pdf = Render(text + Table(523D, Row(Cell(523D, Exact("CELL", 20D) + (nested ? Table(200D, Row(Cell(200D, Exact("INNER", 20D)), 20D)) + Exact("AFTER", 20D) : string.Empty)), height),
            "<w:tblpPr w:vertAnchor=\"page\" w:horzAnchor=\"margin\" w:tblpY=\"2000\"/>") + Exact("ANCHOR", 20D));
        Assert.Contains(pdf.GetPage(1).GetWords(), word => word.Text == "T20");
        Assert.InRange(Below(pdf.GetPage(page), "CELL"), 105D, 125D);
        Assert.Contains(pdf.GetPage(page).GetWords(), word => word.Text == "ANCHOR");
    }

    // The border below a paragraph stays with its last line when the page has room for it, but not for all of the space after it.
    [Fact]
    public void SaveAsPdf_BottomBorderStaysOnThePageOfItsParagraph() {
        string border = Exact("BORDER", 20D, "<w:pBdr><w:bottom w:val=\"single\" w:sz=\"8\" w:space=\"4\" w:color=\"auto\"/></w:pBdr>").Replace("w:after=\"0\"", "w:after=\"1200\"");
        using PdfPigDocument pdf = Render(Exact("TOP", 730D) + border + Exact("NEXT", 20D));
        Assert.Equal(2, pdf.NumberOfPages);
        Assert.Contains(pdf.GetPage(1).Paths, path => path.GetBoundingRectangle() is { Width: > 400D });
        Assert.DoesNotContain(pdf.GetPage(2).Paths, path => path.GetBoundingRectangle() is { Width: > 400D });
        Assert.InRange(Below(pdf.GetPage(2), "NEXT"), 40D, 60D);
    }

    // An inside-aligned table stands at the other side of the even page it moves to, where one anchored on that page stands too.
    [Fact]
    public void SaveAsPdf_InsideAlignedTableThatMovesToTheNextPageChangesSides() {
        double Left(string text) {
            using PdfPigDocument pdf = Render(text + Table(480D, Row(Cell(480D, Exact("CELL", 20D)), 500D),
                "<w:tblpPr w:vertAnchor=\"page\" w:horzAnchor=\"margin\" w:tblpXSpec=\"inside\" w:tblpY=\"2000\"/>") + Exact("ANCHOR", 20D));
            return Assert.Single(pdf.GetPage(2).GetWords(), word => word.Text == "CELL").Letters[0].StartBaseLine.X;
        }
        string covered = string.Concat(Enumerable.Range(1, 20).Select(line => Exact("T" + line, 20D)));
        double anchored = Left("<w:p><w:r><w:br w:type=\"page\"/></w:r></w:p>");
        Assert.InRange(anchored, 75D, 90D);
        Assert.Equal(anchored, Left(covered), 0.1D);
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

    // The picture that fills a box takes the height of the text with the box, higher or lower than stored.
    [Theory]
    [InlineData(40D, 5, 0, false)]
    [InlineData(200D, 2, 0, true)]
    [InlineData(40D, 5, 90, false)]
    public void SaveAsPdf_PictureOfABoxGrowsAndShrinksWithItsText(double stored, int lines, int turn, bool wrapped) {
        string box = PictureFill(AnchoredShape(1, turn, stored, "339382", string.Concat(Enumerable.Range(1, lines).Select(line => Exact("L" + line, 20D))), "t"), "339382")
            .Replace("<a:noAutofit/>", "<a:spAutoFit/>");
        if (wrapped) box = box.Replace("<wp:wrapNone/>", "<wp:wrapSquare wrapText=\"bothSides\"/>");
        using PdfPigDocument pdf = Render(Exact("BODY", 20D, content: $"<w:r>{box}</w:r>"));
        PdfRectangle picture = PictureBox(pdf);
        // The insets of the box are 3.6 points above and below its text.
        Assert.Equal(lines * 20D + 7.2D, picture.Height, 0.1D);
        if (turn == 0) Assert.Equal(PageHeight - 150D, picture.Top, 0.1D);
    }

    // Word finds the height of such a box with the insets of its stored size. Its corners, its outline and the insets that follow
    // from them then come from the size it has.
    [Theory]
    [InlineData("<a:prstGeom prst=\"roundRect\"><a:avLst/></a:prstGeom>", false, 46.73D, 2.28D)]
    [InlineData("<a:prstGeom prst=\"roundRect\"><a:avLst/></a:prstGeom>", true, 46.73D, 2.28D)]
    [InlineData("<a:prstGeom prst=\"ellipse\"><a:avLst/></a:prstGeom>", false, 85.78D, 29.29D)]
    [InlineData("<a:custGeom><a:avLst/><a:pathLst><a:path w=\"100\" h=\"100\"><a:moveTo><a:pt x=\"0\" y=\"0\"/></a:moveTo><a:lnTo><a:pt x=\"100\" y=\"0\"/></a:lnTo>" +
        "<a:lnTo><a:pt x=\"50\" y=\"100\"/></a:lnTo><a:close/></a:path></a:pathLst></a:custGeom>", false, 27.2D, 0D)]
    public void SaveAsPdf_BoxThatResizesTakesItsShapeFromItsNewSize(string geometry, bool picture, double height, double inset) {
        string box = AnchoredShape(1, 0, 200D, "339382", Exact("BOX", 20D), "t").Replace("<a:noAutofit/>", "<a:spAutoFit/>")
            .Replace("<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom>", geometry);
        using PdfPigDocument pdf = Render(Exact("BODY", 20D, content: $"<w:r>{(picture ? PictureFill(box, "339382") : box)}</w:r>"));
        Page page = pdf.GetPage(1);
        PdfRectangle frame = picture ? PictureBox(pdf) : Assert.Single(page.Paths, path => path.IsFilled).GetBoundingRectangle()!.Value;

        Assert.Equal(height, frame.Height, 0.1D);
        Assert.Equal(200D + 7.2D + inset, page.GetWords().Single(word => word.Text == "BOX").Letters[0].StartBaseLine.X, 0.15D);
    }

    [Fact]
    public void SaveAsPdf_OlderRoundBoxShrinksToItsText() {
        using PdfPigDocument pdf = Render("<w:p><w:r><w:pict xmlns:v=\"urn:schemas-microsoft-com:vml\"><v:roundrect arcsize=\".5\" style=\"position:absolute;margin-left:50pt;margin-top:50pt;width:200pt;height:200pt;z-index:1\" " +
            "fillcolor=\"#339382\" stroked=\"f\"><v:textbox style=\"mso-fit-shape-to-text:t\"><w:txbxContent>" + Exact("BOX", 20D) + "</w:txbxContent></v:textbox></v:roundrect></w:pict></w:r></w:p>");
        Page page = pdf.GetPage(1);

        Assert.InRange(Assert.Single(page.Paths, path => path.IsFilled).GetBoundingRectangle()!.Value.Height, 70D, 90D);
        Assert.Contains(page.GetWords(), word => word.Text == "BOX");
    }

    // Word makes a box that resizes to its text lower than it was stored, in a header as in the text, and the lines go on right below it.
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_WrappedBoxShrinksToItsText(bool header) {
        string box = AnchoredShape(1, 0, 100D, "339382", Exact("BOX", 20D), "t").Replace("<a:noAutofit/>", "<a:spAutoFit/>")
            .Replace("<wp:wrapNone/>", "<wp:wrapTopAndBottom/>");
        string story = Exact("B0", 20D, content: $"<w:r>{box}</w:r>") + string.Concat(Enumerable.Range(1, 12).Select(line => Exact("B" + line, 20D)));
        using PdfPigDocument pdf = header ? Render(Exact("BODY", 20D), story) : Render(story);
        Page page = pdf.GetPage(1);
        var fill = Assert.Single(page.Paths, path => path.IsFilled).GetBoundingRectangle()!.Value;
        // The box starts at 150 points and holds one line of 20 points between its insets of 3.6 points.
        Assert.Equal(27.2D, fill.Height, 0.1D);
        double[] lines = Enumerable.Range(0, 13).Select(line => Below(page, "B" + line)).ToArray();
        Assert.All(lines, y => Assert.True(y < 150D || y > 177D, $"Text at {y} is on the box."));
        Assert.InRange(lines.First(y => y > 150D), 177D, 198D);
    }

    // Such a box keeps the side its position aligns, whether it shrinks or grows.
    [Theory]
    [InlineData("center", 100D, false)]
    [InlineData("bottom", 100D, false)]
    [InlineData("bottom", 100D, true)]
    [InlineData("bottom", 10D, false)]
    [InlineData("center", 10D, true)]
    public void SaveAsPdf_BoxThatResizesToItsTextKeepsItsAlignment(string alignment, double height, bool wraps) {
        string box = AnchoredShape(1, 0, height, "339382", Exact("BOX", 20D), "t").Replace("<a:noAutofit/>", "<a:spAutoFit/>");
        int vertical = box.IndexOf("<wp:positionV", StringComparison.Ordinal), end = box.IndexOf("</wp:positionV>", StringComparison.Ordinal);
        box = box.Substring(0, vertical) + $"<wp:positionV relativeFrom=\"page\"><wp:align>{alignment}</wp:align>" + box.Substring(end);
        if (wraps) box = box.Replace("<wp:wrapNone/>", "<wp:wrapTopAndBottom/>");
        using PdfPigDocument pdf = Render(Exact("B0", 20D, content: $"<w:r>{box}</w:r>"));
        Page page = pdf.GetPage(1);
        var fill = Assert.Single(page.Paths, path => path.IsFilled).GetBoundingRectangle()!.Value;
        Assert.Equal(27.2D, fill.Height, 0.1D);
        Assert.Equal(alignment == "bottom" ? 0D : (page.Height - 27.2D) / 2D, fill.Bottom, 0.1D);
        Assert.InRange(page.GetWords().Single(word => word.Text == "BOX").Letters[0].StartBaseLine.Y, fill.Bottom, fill.Top);
    }

    // A box that does not wrap its line is as wide as that line, and the text beside it keeps clear of that width.
    [Theory]
    [InlineData("<wp:posOffset>2540000</wp:posOffset>", 200D)]
    [InlineData("<wp:align>center</wp:align>", null)]
    public void SaveAsPdf_TextKeepsClearOfTheWidthOfAnUnwrappedLine(string position, double? left) {
        string line = string.Join("_", Enumerable.Repeat("BOX", 9));
        string box = AnchoredShape(1, 0, 27.2D, "339382", Exact(line, 20D), "t").Replace("<a:noAutofit/>", "<a:spAutoFit/>")
            .Replace("<wps:bodyPr ", "<wps:bodyPr wrap=\"none\" ").Replace("<wp:posOffset>2540000</wp:posOffset>", position)
            .Replace("<wp:wrapNone/>", "<wp:wrapSquare wrapText=\"bothSides\"/>").Replace("2540000\" cy=", "1270000\" cy=");
        using PdfPigDocument pdf = Render(Exact(string.Join(" ", Enumerable.Repeat("text", 250)), 20D, content: $"<w:r>{box}</w:r>"));
        Page page = pdf.GetPage(1);
        var fill = Assert.Single(page.Paths, path => path.IsFilled).GetBoundingRectangle()!.Value;
        Assert.InRange(fill.Width, 150D, 350D);
        Assert.Equal(left ?? (595.3D - fill.Width) / 2D, fill.Left, 0.5D);
        double top = page.Height - fill.Top, bottom = page.Height - fill.Bottom;
        var beside = page.GetWords().Where(word => word.Text == "text" && page.Height - word.BoundingBox.Bottom is var y && y > top + 1D && y < bottom + 10D).ToList();
        Assert.Contains(beside, word => word.BoundingBox.Right <= fill.Left + 0.01D);
        Assert.Contains(beside, word => word.BoundingBox.Left >= fill.Right - 0.01D);
        Assert.DoesNotContain(beside, word => word.BoundingBox.Right > fill.Left + 0.01D && word.BoundingBox.Left < fill.Right - 0.01D);
        // The line is not measured as if it wrapped, so whole lines follow right below the box.
        Assert.Contains(page.GetWords(), word => word.Text == "text" && page.Height - word.BoundingBox.Bottom is var y && y > bottom && y < bottom + 40D &&
            word.BoundingBox.Left > fill.Left && word.BoundingBox.Right < fill.Right);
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

    // More kept blocks than a page can hold break like any other text.
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_LongChainOfKeptBlocksBreaksAcrossPages(bool tables) {
        string body = string.Concat(Enumerable.Range(0, 300).Select(line => {
            string kept = Exact("K" + line, 20D, "<w:keepNext/>");
            // Word joins tables without a paragraph between them.
            return tables ? Table(200D, Row(Cell(200D, kept))) + Exact(string.Empty, 1D, "<w:keepNext/>") : kept;
        }));
        using PdfPigDocument pdf = Render(body + Exact("END", 20D));
        Assert.True(pdf.NumberOfPages > 5);
        Assert.Equal(301, pdf.GetPages().Sum(page => page.GetWords().Count()));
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

    // A row's first paragraph can be in a content control; the ones behind it do not keep the row.
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void SaveAsPdf_TableRowIsKeptWithNextByTheFirstParagraphItShows(bool kept) {
        string Line(string text, bool keep) => Exact(text, 20D, keep ? "<w:keepNext/>" : string.Empty);
        string first = "<w:sdt><w:sdtContent>" + Line("R1", kept) + "</w:sdtContent></w:sdt>";
        using PdfPigDocument pdf = Render(Exact("FILLER", 720D) + Table(400D, Row(Cell(400D, first + Line("X1", !kept))) + Row(Cell(400D, Exact("R2", 20D)))) + Exact("END", 20D));

        int PageOf(string text) => pdf.GetPages().Single(item => item.GetWords().Any(word => word.Text == text)).Number;
        Assert.Equal(new[] { kept ? 2 : 1, 2 }, new[] { PageOf("R1"), PageOf("R2") });
    }

    // The first row's part of a table style decides for that row, over the rest of the style and the document defaults but under the paragraph style.
    [Theory]
    [InlineData(" w:val=\"0\"", "<w:keepNext/>", 1)]
    [InlineData("", "", 2)]
    [InlineData("", "", 2, "<w:keepNext w:val=\"0\"/>")]
    [InlineData(" w:val=\"0\"", "", 1, "<w:keepNext/>")]
    [InlineData("", "", 1, "", "<w:keepNext w:val=\"0\"/>")]
    public void SaveAsPdf_TableStyleKeepsItsFirstRowWithTheNextOnlyWhenThatRowsPartSaysSo(string firstRow, string table, int page, string defaults = "", string normal = "") {
        string styled = Table(400D, Row(Cell(400D, Exact("R1", 20D))) + Row(Cell(400D, Exact("R2", 20D))))
            .Replace("<w:tblPr>", "<w:tblPr><w:tblStyle w:val=\"Kept\"/>").Replace("</w:tblPr>", "<w:tblLook w:val=\"0020\" w:firstRow=\"1\"/></w:tblPr>");
        using PdfPigDocument pdf = Render(Exact("FILLER", 740D) + styled + Exact("END", 20D),
            styles: $"<w:docDefaults><w:pPrDefault><w:pPr>{defaults}</w:pPr></w:pPrDefault></w:docDefaults><w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Base\"><w:name w:val=\"Base\"/><w:pPr>{normal}</w:pPr></w:style>" +
                $"<w:style w:type=\"table\" w:styleId=\"Kept\"><w:name w:val=\"Kept\"/><w:pPr>{table}</w:pPr>" +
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

    // A positioned table inside a cell keeps its columns, and the text of the cell runs beside it.
    [Fact]
    public void SaveAsPdf_PositionedTableInsideACellKeepsItsColumns() {
        string inner = Table(200D, Row(Cell(100D, Exact("LEFT", 20D)) + Cell(100D, Exact("RIGHT", 20D))),
            "<w:tblpPr w:vertAnchor=\"text\" w:horzAnchor=\"margin\" w:tblpY=\"1\"/>");
        using PdfPigDocument pdf = Render(Table(400D, Row(Cell(400D, Exact("TITLE", 20D) + inner + Exact("NOTE", 20D)))) + Exact("END", 20D));
        Page page = pdf.GetPage(1);
        Assert.Equal(Below(page, "LEFT"), Below(page, "RIGHT"), 0.1D);
        Assert.Equal(Below(page, "TITLE") + 20D, Below(page, "LEFT"), 1D);
        Assert.Equal(Below(page, "LEFT"), Below(page, "NOTE"), 1D);
        double Left(string text) => page.GetWords().Single(word => word.Text == text).BoundingBox.Left;
        Assert.True(Left("NOTE") > Left("RIGHT") + 90D);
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

    // A legacy check box is a square as large as a line of its font, not a character of another font. A separator without a result changes nothing.
    [Theory]
    [InlineData(0, 0, false)]
    [InlineData(1, 2, false)]
    [InlineData(0, 0, true)]
    public void SaveAsPdf_LegacyCheckBoxIsASquareOfTheLineHeight(int ticked, int crossLines, bool separated) {
        const string properties = "<w:rPr><w:rFonts w:ascii=\"Arial\" w:hAnsi=\"Arial\" w:cs=\"Arial\"/><w:sz w:val=\"40\"/></w:rPr>";
        string Part(string content) => $"<w:r>{properties}{content}</w:r>";
        using PdfPigDocument pdf = Render("<w:p>" + Part("<w:t>A</w:t>") +
            Part($"<w:fldChar w:fldCharType=\"begin\"><w:ffData><w:enabled/><w:checkBox><w:sizeAuto/><w:default w:val=\"{ticked}\"/></w:checkBox></w:ffData></w:fldChar>") +
            Part("<w:instrText xml:space=\"preserve\"> FORMCHECKBOX </w:instrText>") +
            (separated ? Part("<w:fldChar w:fldCharType=\"separate\"/>") : null) + Part("<w:fldChar w:fldCharType=\"end\"/>") + Part("<w:t>B</w:t>") + "</w:p>");
        Page page = pdf.GetPage(1);
        Letter Find(string text) => Assert.Single(page.Letters, letter => letter.Value == text);
        // Arial's line is 1.15 times its size.
        Assert.Equal(23D, Find("B").StartBaseLine.X - Find("A").EndBaseLine.X, 0.3D);
        var strokes = page.Paths.Where(path => path.IsStroked).Select(path => path.GetBoundingRectangle()!.Value).ToArray();
        Assert.Equal(1 + crossLines, strokes.Length);
        Assert.All(strokes, stroke => { Assert.Equal(stroke.Width, stroke.Height, 0.1D); Assert.InRange(stroke.Width, 19D, 23D); });
    }

    // The box pushes the paragraph that anchors it off the page. Word then starts the next page with that paragraph and the box,
    // and the lines before it stay where they were without the box.
    [Fact]
    public void SaveAsPdf_BoxThatPushesItsParagraphGoesToTheNextPageWithIt() {
        string box = AnchoredShape(1, 0, 150D, "339382", Exact("BOX", 20D), "t").Replace("<wp:wrapNone/>", "<wp:wrapTopAndBottom/>");
        using PdfPigDocument pdf = Render(string.Concat(Enumerable.Range(1, 32).Select(line => Exact("B" + line, 20D))) +
            Exact("ANCHOR", 20D, content: $"<w:r>{box}</w:r>"));
        Assert.Equal(2, pdf.NumberOfPages);
        Page first = pdf.GetPage(1);
        Assert.Equal(620D, Below(first, "B32") - Below(first, "B1"), 0.1D);
        Assert.Empty(first.Paths.Where(path => path.IsFilled));
        Assert.Equal(new[] { "ANCHOR", "BOX" }, pdf.GetPage(2).GetWords().Select(word => word.Text).OrderBy(text => text));
    }

    // Only the height of its text has to fit above a drawing, not the extra distance of multiple line spacing, for an empty
    // line as well. The next line then stands right below the drawing.
    [Theory]
    [InlineData(20D)]
    [InlineData(30D)]
    public void SaveAsPdf_EmptyLineStandsAboveADrawingWithoutItsExtraSpacing(double room) {
        double top = 36D + 60D + room;
        string box = AnchoredShape(1, 0, 40D, "339382", null, "t").Replace("<wp:wrapNone/>", "<wp:wrapTopAndBottom/>")
            .Replace($"<wp:posOffset>{Emus(150D)}<", $"<wp:posOffset>{Emus(top)}<");
        using PdfPigDocument pdf = Render(Exact("FIRST", 60D, content: $"<w:r>{box}</w:r>") +
            "<w:p><w:pPr><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"720\" w:lineRule=\"auto\"/></w:pPr></w:p>" + Exact("NEXT", 20D));
        Assert.InRange(Below(pdf.GetPage(1), "NEXT") - (top + 40D), 10D, 20D);
    }

    // A floating shape can take its size as a share of the page, whether it holds text or not.
    [Theory]
    [InlineData(null)]
    [InlineData("BOX")]
    public void SaveAsPdf_FloatingShapeTakesItsShareOfThePage(string? text) {
        string shape = AnchoredShape(1, 0, 40D, "339382", text == null ? null : Exact(text, 20D), "t").Replace("</wp:anchor>",
            "<wp14:sizeRelH xmlns:wp14=\"http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing\" relativeFrom=\"page\"><wp14:pctWidth>40000</wp14:pctWidth></wp14:sizeRelH>" +
            "<wp14:sizeRelV xmlns:wp14=\"http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing\" relativeFrom=\"page\"><wp14:pctHeight>50000</wp14:pctHeight></wp14:sizeRelV></wp:anchor>");
        using PdfPigDocument pdf = Render(Exact("BODY", 20D, content: $"<w:r>{shape}</w:r>"));
        Page page = pdf.GetPage(1);
        var fill = Assert.Single(page.Paths, path => path.IsFilled).GetBoundingRectangle()!.Value;
        Assert.Equal(page.Width * 0.4D, fill.Width, 0.2D);
        Assert.Equal(page.Height * 0.5D, fill.Height, 0.2D);
        Assert.Equal(PageHeight - 150D, fill.Top, 0.2D);
    }

    // A line without a height of its own keeps the text out of the height the page gives it.
    [Fact]
    public void SaveAsPdf_TextStandsBelowALineWhoseHeightIsAShareOfThePage() {
        string shape = AnchoredShape("line", 200D, 0D).Replace("<wp:wrapNone/>", "<wp:wrapTopAndBottom/>").Replace("</wp:anchor>",
            "<wp14:sizeRelV xmlns:wp14=\"http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing\" relativeFrom=\"page\"><wp14:pctHeight>50000</wp14:pctHeight></wp14:sizeRelV></wp:anchor>");
        using PdfPigDocument pdf = Render(Exact("FIRST", 60D, content: $"<w:r>{shape}</w:r>") + Exact("SECOND", 100D) + Exact("THIRD", 20D));
        Assert.True(Below(pdf.GetPage(1), "THIRD") > 150D + PageHeight / 2D);
    }

    // A group whose text box is empty, above a paragraph that shows no text either, leaves the header without text.
    [Fact]
    public void SaveAsPdf_HeaderWithAnEmptyGroupedTextBoxIsExported() {
        string group = AnchoredShape(1, 0, 40D, "339382", "<w:p/>", "t")
            .Replace("2010/wordprocessingShape\"><wps:wsp>", "2010/wordprocessingGroup\"><wpg:wgp xmlns:wpg=\"http://schemas.microsoft.com/office/word/2010/wordprocessingGroup\"><wpg:cNvGrpSpPr/>" +
                $"<wpg:grpSpPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"{Emus(200D)}\" cy=\"{Emus(40D)}\"/><a:chOff x=\"0\" y=\"0\"/><a:chExt cx=\"{Emus(200D)}\" cy=\"{Emus(40D)}\"/></a:xfrm></wpg:grpSpPr><wps:wsp>")
            .Replace("</wps:wsp></a:graphicData>", "</wps:wsp></wpg:wgp></a:graphicData>");
        Assert.Contains("wpg:wgp", group);
        using PdfPigDocument pdf = Render(Exact("BODY", 20D), $"<w:p><w:r>{group}</w:r></w:p>" +
            "<w:p><w:pPr><w:jc w:val=\"right\"/></w:pPr><w:del w:id=\"1\" w:author=\"A\"><w:r><w:delText>OLD</w:delText></w:r></w:del></w:p>");
        Assert.Equal(new[] { "BODY", "OLD" }, pdf.GetPage(1).GetWords().Select(word => word.Text).OrderBy(text => text));
    }

    // A legacy rectangle, rounded rectangle or ellipse that is positioned freely takes no room in the text.
    [Theory]
    [InlineData("rect", "300pt")]
    [InlineData("rect", "25pc")]
    [InlineData("roundrect", "300pt")]
    [InlineData("oval", "300pt")]
    public void SaveAsPdf_FloatingLegacyShapeLeavesTheTextInPlace(string element, string height) {
        string shape = $"<w:r><w:pict><v:{element} xmlns:v=\"urn:schemas-microsoft-com:vml\" id=\"s1\" style=\"position:absolute;margin-left:200pt;margin-top:150pt;" +
            $"width:120pt;height:{height};z-index:1;mso-position-horizontal-relative:page;mso-position-vertical-relative:page\" fillcolor=\"#339382\" stroked=\"f\"/></w:pict></w:r>";
        using PdfPigDocument pdf = Render(Exact("FIRST", 20D, content: shape) + Exact("NEXT", 20D));
        Page page = pdf.GetPage(1);
        Assert.Equal(20D, Below(page, "NEXT") - Below(page, "FIRST"), 0.1D);
        var fill = Assert.Single(page.Paths, path => path.IsFilled).GetBoundingRectangle()!.Value;
        Assert.Equal(200D, fill.Left, 0.2D);
        Assert.Equal(PageHeight - 150D, fill.Top, 0.2D);
        Assert.Equal(300D, fill.Height, 0.2D);
    }

    // A legacy shape in the text hangs from the top of its line, unless its anchor is locked; then it stands at the line's foot.
    [Theory]
    [InlineData("", 0D, 12D)]
    [InlineData("<w10:anchorlock xmlns:w10=\"urn:schemas-microsoft-com:office:word\"/>", 45D, 60D)]
    public void SaveAsPdf_LegacyShapeInTheTextFollowsItsAnchorLock(string anchorLock, double least, double most) {
        string shape = "<w:r><w:pict><v:rect xmlns:v=\"urn:schemas-microsoft-com:vml\" id=\"s1\" style=\"width:200pt;height:2pt\" fillcolor=\"#339382\" stroked=\"f\">" +
            anchorLock + "</v:rect></w:pict></w:r>";
        using PdfPigDocument pdf = Render(Exact("FIRST", 20D) +
            "<w:p><w:pPr><w:spacing w:before=\"0\" w:after=\"0\"/><w:rPr><w:sz w:val=\"80\"/></w:rPr></w:pPr>" + shape + "</w:p>" + Exact("NEXT", 20D));
        Page page = pdf.GetPage(1);
        var fill = Assert.Single(page.Paths, path => path.IsFilled).GetBoundingRectangle()!.Value;
        Assert.InRange(PageHeight - fill.Bottom - Below(page, "FIRST"), least, most);
    }

    // Floating drawings between the last page break and the paragraph mark stay with the mark on the page of the break. A space after them goes to the next page with them.
    [Theory]
    [InlineData("", 1)]
    [InlineData("<w:r><w:t xml:space=\"preserve\"> </w:t></w:r>", 2)]
    public void SaveAsPdf_FloatingDrawingAfterTheLastPageBreakStaysWithTheParagraphMark(string content, int page) {
        using PdfPigDocument pdf = Render("<w:p><w:r><w:t>TEXT</w:t></w:r><w:r><w:br w:type=\"page\"/></w:r><w:r>" + AnchoredShape("rect", 60D, 30D) + "</w:r>" + content + "</w:p>" + Paragraph("END", 240));
        Assert.Contains(pdf.GetPage(page).Paths, path => path.IsStroked && path.StrokeColor.ToRGBValues() == (1D, 0D, 0D));
        double Line(int number, string text) => pdf.GetPage(number).GetWords().Single(word => word.Text == text).Letters[0].StartBaseLine.Y;
        Assert.Equal(page == 1, Math.Abs(Line(1, "TEXT") - Line(2, "END")) < 0.5D);
    }
}
