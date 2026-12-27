using System.Text;
using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests;

// Positions Word gives to the lines, columns and rows of a table.
public partial class Word {
    // Two cells share an edge: the line one of them asks for shows, although the other cell asks for none.
    [Theory]
    [InlineData("nil", true)]
    [InlineData("none", true)]
    [InlineData(null, false)]
    public void SaveAsPdf_CellBorderShowsNextToACellWithoutOne(string? neighbour, bool asked) {
        string left = asked ? "<w:tcBorders><w:right w:val=\"single\" w:sz=\"8\"/></w:tcBorders>" : string.Empty;
        string right = neighbour == null ? string.Empty : "<w:tcBorders><w:left w:val=\"" + neighbour + "\"/></w:tcBorders>";
        using WordDocument document = LoadReviewMarkupDocument(GeometryTable("", new[] { 3000, 3000 },
            "<w:tr>" + GeometryCell(3000, left, GeometryLine("Left")) + GeometryCell(3000, right, GeometryLine("Right")) + "</w:tr>"));
        string operators = PdfOperatorSearchText.From(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes());
        Assert.Equal(asked, operators.Contains(" RG", StringComparison.Ordinal));
    }

    // Google Docs writes whole twips with a decimal part.
    [Theory]
    [InlineData("400")]
    [InlineData("400.0")]
    public void SaveAsPdf_CellMarginWithADecimalPartKeepsItsWidth(string margin) {
        double Start(string width) {
            using PdfPigDocument pdf = RenderTextFlow(GeometryTable("", new[] { 6000 }, "<w:tr>" +
                GeometryCell(6000, "<w:tcMar><w:left w:w=\"" + width + "\" w:type=\"dxa\"/></w:tcMar>", GeometryLine("Text")) + "</w:tr>"), "");
            return TextFlowWord(pdf, "Text").X;
        }
        Assert.Equal(20D, Start(margin) - Start("0"), 1);
    }

    // The row holds one line and three quarters: the second line shows as far as the row reaches.
    [Fact]
    public void SaveAsPdf_ExactRowShowsTheLineItCutsOff() {
        using WordDocument document = LoadReviewMarkupDocument(GeometryTable("", new[] { 6000 },
            "<w:tr><w:trPr><w:trHeight w:val=\"700\" w:hRule=\"exact\"/></w:trPr>" +
            GeometryCell(6000, "", GeometryLine("First") + GeometryLine("Second")) + "</w:tr>"));
        // The report names the text that is cut off, as Word cuts it.
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false })
            .ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        Assert.Equal(new[] { "First", "Second" }, pdf.GetPage(1).GetWords().Select(word => word.Text));
    }

    // Three lines of the row fit on the page. The first column keeps two, as its paragraph may not leave one line
    // alone; the second keeps three. The merged cell beside them breaks on its own and sets no line for them.
    [Fact]
    public void SaveAsPdf_BreakingRowBesideAMergedCellKeepsEachCellsFittingLines() {
        static string Lines(string name, int count) =>
            "<w:p><w:pPr><w:widowControl/><w:spacing w:after=\"0\" w:line=\"400\" w:lineRule=\"exact\"/></w:pPr><w:r>" +
            string.Join("<w:br/>", Enumerable.Range(1, count).Select(line => "<w:t>" + name + line + "</w:t>")) + "</w:r></w:p>";
        using PdfPigDocument pdf = RenderTextFlow(string.Concat(Enumerable.Repeat(GeometryLine("Filler"), 31)) +
            GeometryTable("", new[] { 2000, 3000, 3000 },
                "<w:tr>" + GeometryCell(2000, "<w:vMerge w:val=\"restart\"/>", Lines("M", 4)) +
                GeometryCell(3000, "", Lines("A", 4)) + GeometryCell(3000, "", Lines("B", 6)) + "</w:tr>" +
                "<w:tr>" + GeometryCell(2000, "<w:vMerge/>", "<w:p/>") + GeometryCell(3000, "", GeometryLine("Last")) +
                GeometryCell(3000, "", GeometryLine("Row")) + "</w:tr>"), "");
        Assert.Equal(new[] { "A3", "A4", "B4", "B5", "B6" },
            pdf.GetPage(2).GetWords().Select(word => word.Text).Where(text => text.Length == 2 && text[0] != 'M').OrderBy(text => text, StringComparer.Ordinal));
    }

    // Three lines fit. The first column's three-line paragraph stays whole beside single lines, of which the page
    // keeps two and the space below the second does not fit.
    [Fact]
    public void SaveAsPdf_BreakingRowSplitsWhereNoLineSuitsAllCells() {
        static string Line(string text, int after) =>
            "<w:p><w:pPr><w:widowControl/><w:spacing w:after=\"" + after + "\" w:line=\"400\" w:lineRule=\"exact\"/></w:pPr><w:r><w:t>" + text + "</w:t></w:r></w:p>";
        using PdfPigDocument pdf = RenderTextFlow(string.Concat(Enumerable.Repeat(GeometryLine("Filler"), 31)) +
            GeometryTable("", new[] { 3000, 3000 }, "<w:tr>" +
                GeometryCell(3000, "", Line("A1", 0).Replace("</w:t>", "</w:t><w:br/><w:t>A2</w:t><w:br/><w:t>A3</w:t>")) +
                GeometryCell(3000, "", Line("B1", 400) + Line("B2", 400) + Line("B3", 0)) + "</w:tr>"), "");
        Assert.Equal(new[] { "A1", "A2", "A3", "B1" },
            pdf.GetPage(1).GetWords().Select(word => word.Text).Where(text => text.Length == 2).OrderBy(text => text, StringComparer.Ordinal));
    }

    // The table covers the last ten lines, which have no room below it, so it goes to the next page. The current layout moves the lines kept with it as well.
    [Theory]
    [InlineData(15, 0, "Anchor")]
    [InlineData(15, 1, "L20")]
    [InlineData(15, 3, "L18")]
    [InlineData(14, 3, "Anchor")]
    public void SaveAsPdf_TextKeptWithATableThatCoversEarlierTextGoesToTheNextPageWithIt(int mode, int kept, string first) {
        string lines = string.Concat(Enumerable.Range(1, 20).Select(line => line > 20 - kept ? GeometryLine("L" + line).Replace("<w:pPr>", "<w:pPr><w:keepNext/>") : GeometryLine("L" + line)));
        string table = GeometryTable("<w:tblpPr w:vertAnchor=\"page\" w:horzAnchor=\"margin\" w:tblpX=\"0\" w:tblpY=\"5440\"/>", new[] { 9026 },
            "<w:tr><w:trPr><w:cantSplit/><w:trHeight w:val=\"8000\" w:hRule=\"exact\"/></w:trPr>" + GeometryCell(9026, "", GeometryLine("Table")) + "</w:tr>").Replace("</w:tbl><w:p/>", "</w:tbl>");
        using PdfPigDocument pdf = RenderTextFlow(lines + table + GeometryLine("Anchor"), "", compatibilityMode: mode);
        Assert.Equal(2, pdf.NumberOfPages);
        Assert.Equal(first, pdf.GetPage(2).GetWords().OrderByDescending(word => word.Letters[0].StartBaseLine.Y).First().Text);
        Assert.Contains(pdf.GetPage(2).GetWords(), word => word.Text == "Table");
    }

    // The second column ends on the first page and asks for no line on the next one, where one small line is left.
    [Fact]
    public void SaveAsPdf_CellThatEndedTakesNoLineOnTheNextPage() {
        double After(string second) {
            using PdfPigDocument pdf = RenderTextFlow(string.Concat(Enumerable.Repeat(GeometryLine("Filler"), 34)) +
                GeometryTable("", new[] { 3000, 3000 }, "<w:tr>" +
                    GeometryCell(3000, "", string.Concat(Enumerable.Range(1, 5).Select(line =>
                        "<w:p><w:pPr><w:widowControl w:val=\"0\"/><w:spacing w:after=\"0\" w:line=\"100\" w:lineRule=\"exact\"/></w:pPr><w:r><w:rPr><w:sz w:val=\"8\"/></w:rPr><w:t>S" + line + "</w:t></w:r></w:p>"))) +
                    second + "</w:tr>") + GeometryLine("After"), "");
            Assert.Equal(2, pdf.NumberOfPages);
            return TextFlowWord(pdf, "After").Y;
        }
        string small = "<w:p><w:pPr><w:spacing w:after=\"0\" w:line=\"100\" w:lineRule=\"exact\"/></w:pPr></w:p>";
        Assert.Equal(After(GeometryCell(3000, "", string.Concat(Enumerable.Repeat(small, 5)))), After(GeometryCell(3000, "", small)), 1);
    }

    // Lines of 20 points: five rows of 100 and seven lines of the sixth fill 640 of the 648 points of text on a page,
    // which fits the page below 150. Word 2013 layout then moves the lines below the text area on as well.
    [Theory]
    [InlineData(WordCompatibilityMode.Word2010, 8)]
    [InlineData(WordCompatibilityMode.Word2013, 4)]
    public void SaveAsPdf_PageAnchoredTableKeepsItsPlaceWhenARowSplits(WordCompatibilityMode mode, int firstLineOnNextPage) {
        string rows = string.Concat(Enumerable.Range(1, 5).Select(row =>
            "<w:tr><w:trPr><w:cantSplit/><w:trHeight w:val=\"2000\" w:hRule=\"exact\"/></w:trPr>" + GeometryCell(9360, "", GeometryLine("ROW" + row)) + "</w:tr>"));
        using WordDocument document = LoadReviewMarkupDocument(GeometryTable(
            "<w:tblpPr w:vertAnchor=\"page\" w:horzAnchor=\"margin\" w:tblpY=\"3000\"/>", new[] { 9360 },
            rows + "<w:tr>" + GeometryCell(9360, "", string.Concat(Enumerable.Range(1, 10).Select(line => GeometryLine("LINE" + line)))) + "</w:tr>"));
        document.CompatibilitySettings.CompatibilityMode = mode;
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes());
        Assert.Equal(Enumerable.Range(firstLineOnNextPage, 11 - firstLineOnNextPage).Select(line => "LINE" + line), pdf.GetPage(2).GetWords().Select(word => word.Text));
        // The second page starts at the top margin, 72.
        Assert.Equal(78D, TextFlowWord(pdf, "LINE" + firstLineOnNextPage).Y - TextFlowWord(pdf, "ROW1").Y, 0);
    }

    // The first cell's text starts where the table's edge would without its default indent; the last cell's text
    // ends on the right margin.
    [Fact]
    public void SaveAsPdf_SpacedTableOfAnOlderLayoutFillsTheTextWidthWithItsText() {
        string text = string.Join(" ", Enumerable.Repeat("word", 120));
        using PdfPigDocument pdf = RenderTextFlow(
            "<w:tbl><w:tblPr><w:tblW w:w=\"0\" w:type=\"auto\"/><w:tblCellSpacing w:w=\"50\" w:type=\"dxa\"/>" +
            "<w:tblBorders><w:top w:val=\"single\" w:sz=\"4\"/><w:left w:val=\"single\" w:sz=\"4\"/><w:bottom w:val=\"single\" w:sz=\"4\"/><w:right w:val=\"single\" w:sz=\"4\"/></w:tblBorders>" +
            "<w:tblCellMar><w:left w:w=\"80\" w:type=\"dxa\"/><w:right w:w=\"80\" w:type=\"dxa\"/></w:tblCellMar></w:tblPr>" +
            "<w:tblGrid><w:gridCol w:w=\"3000\"/><w:gridCol w:w=\"6000\"/></w:tblGrid><w:tr>" +
            "<w:tc><w:p><w:r><w:t>" + text + "</w:t></w:r></w:p></w:tc>" +
            "<w:tc><w:p><w:pPr><w:jc w:val=\"right\"/></w:pPr><w:r><w:t>End</w:t></w:r></w:p><w:p><w:r><w:t>" + text + "</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p/>",
            "", compatibilityMode: 12);
        var end = Assert.Single(pdf.GetPage(1).GetWords(), word => word.Text == "End").Letters.Last();
        Assert.Equal(595.3D - 72D, end.EndBaseLine.X, 0);
    }

    // Word asks for no more than 22 inches for a cell, however long its unwrapped text.
    [Fact]
    public void SaveAsPdf_LongTextStopsTakingRoomFromItsNeighbourColumn() {
        double Second(int words) {
            using PdfPigDocument pdf = RenderTextFlow(
                "<w:tbl><w:tblPr><w:tblW w:w=\"0\" w:type=\"auto\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"3000\"/><w:gridCol w:w=\"6000\"/></w:tblGrid><w:tr>" +
                "<w:tc><w:p><w:r><w:t>" + string.Join(" ", Enumerable.Repeat("name", 40)) + "</w:t></w:r></w:p></w:tc>" +
                "<w:tc><w:p><w:r><w:t>Start " + string.Join(" ", Enumerable.Repeat("text", words)) + "</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p/>", "");
            return TextFlowWord(pdf, "Start").X;
        }
        Assert.Equal(Second(100), Second(400), 1);
    }

    // A row is as high as asked for plus its top margin and half of the line below it.
    [Fact]
    public void SaveAsPdf_RowHeightAddsTheTopMarginToTheLineBelow() {
        double After(int margin) {
            using PdfPigDocument pdf = RenderTextFlow(GeometryTable(
                "<w:tblBorders><w:bottom w:val=\"single\" w:sz=\"24\"/></w:tblBorders>", new[] { 6000 },
                "<w:tr><w:trPr><w:trHeight w:val=\"800\"/></w:trPr>" + GeometryCell(6000,
                    "<w:tcMar><w:top w:w=\"" + margin + "\" w:type=\"dxa\"/></w:tcMar>", GeometryLine("Cell")) + "</w:tr>") + GeometryLine("After"), "");
            return TextFlowWord(pdf, "After").Y;
        }
        Assert.Equal(5D, After(0) - After(100), 1);
    }

    // The space before a paragraph lies above its top line, where it still shares the space after the last paragraph.
    [Fact]
    public void SaveAsPdf_SpaceAboveATopBorderSharesTheSpaceBeforeIt() {
        double Gap(string border) {
            using PdfPigDocument pdf = RenderTextFlow(
                "<w:p><w:pPr><w:spacing w:after=\"400\"/></w:pPr><w:r><w:t>First</w:t></w:r></w:p>" +
                "<w:p><w:pPr>" + border + "<w:spacing w:before=\"200\"/></w:pPr><w:r><w:t>Second</w:t></w:r></w:p>", "");
            return TextFlowWord(pdf, "First").Y - TextFlowWord(pdf, "Second").Y;
        }
        Assert.Equal(2D, Gap("<w:pBdr><w:top w:val=\"single\" w:sz=\"8\" w:space=\"1\"/></w:pBdr>") - Gap(string.Empty), 0);
    }

    // The indents of a style that numbers its paragraphs go with the number.
    [Fact]
    public void SaveAsPdf_ParagraphTakenOutOfItsStylesListLosesTheStylesIndents() {
        using PdfPigDocument pdf = RenderTextFlow(
            "<w:p><w:pPr><w:pStyle w:val=\"Item\"/><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"0\"/></w:numPr></w:pPr><w:r><w:t>First</w:t><w:br/><w:t>Second</w:t></w:r></w:p>",
            "<w:style w:type=\"paragraph\" w:styleId=\"Base\"><w:name w:val=\"Base\"/><w:pPr><w:ind w:left=\"720\"/></w:pPr></w:style>" +
            "<w:style w:type=\"paragraph\" w:styleId=\"Item\"><w:name w:val=\"Item\"/><w:basedOn w:val=\"Base\"/><w:pPr><w:numPr><w:numId w:val=\"1\"/></w:numPr></w:pPr></w:style>");
        Assert.Equal(72D, TextFlowWord(pdf, "First").X, 0);
        Assert.Equal(72D, TextFlowWord(pdf, "Second").X, 0);
    }

    // A cell's own none removes its side like nil once it carries a size, space or colour; bare, it counts as not set.
    [Theory]
    [InlineData("w:val=\"nil\"", false)]
    [InlineData("w:val=\"none\"", true)]
    [InlineData("w:val=\"none\" w:sz=\"0\" w:space=\"0\" w:color=\"auto\"", true)]
    [InlineData("w:val=\"none\" w:sz=\"4\"", false)]
    [InlineData("w:val=\"none\" w:space=\"4\"", false)]
    [InlineData("w:val=\"none\" w:sz=\"0\" w:color=\"000000\"", false)]
    public void SaveAsPdf_CellBorderOfNoneHidesTheTableBorderOnlyWithItsOwnValues(string border, bool visible) {
        string sides = "<w:tcBorders>" + string.Concat(new[] { "top", "left", "bottom", "right" }.Select(side => "<w:" + side + " " + border + "/>")) + "</w:tcBorders>";
        string grid = "<w:tblBorders>" + string.Concat(new[] { "top", "left", "bottom", "right" }.Select(side => "<w:" + side + " w:val=\"single\" w:sz=\"8\"/>")) + "</w:tblBorders>";
        using WordDocument document = LoadReviewMarkupDocument(GeometryTable(grid, new[] { 3000 },
            "<w:tr>" + GeometryCell(3000, sides, GeometryLine("Cell")) + "</w:tr>"));
        string operators = PdfOperatorSearchText.From(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes());
        Assert.Equal(visible, operators.Contains(" RG", StringComparison.Ordinal));
    }

    private static string GeometryTable(string properties, int[] columns, string rows) =>
        "<w:tbl><w:tblPr>" + properties + "<w:tblW w:w=\"" + columns.Sum() + "\" w:type=\"dxa\"/><w:tblLayout w:type=\"fixed\"/></w:tblPr><w:tblGrid>" +
        string.Concat(columns.Select(width => "<w:gridCol w:w=\"" + width + "\"/>")) + "</w:tblGrid>" + rows + "</w:tbl><w:p/>";

    private static string GeometryCell(int width, string properties, string content) =>
        "<w:tc><w:tcPr><w:tcW w:w=\"" + width + "\" w:type=\"dxa\"/>" + properties + "</w:tcPr>" + content + "</w:tc>";

    private static string GeometryLine(string text) =>
        "<w:p><w:pPr><w:spacing w:after=\"0\" w:line=\"400\" w:lineRule=\"exact\"/></w:pPr><w:r><w:t>" + text + "</w:t></w:r></w:p>";
}
