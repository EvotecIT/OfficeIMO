using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfLetter = UglyToad.PdfPig.Content.Letter;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

public partial class Word {
    private const string FixedColumns = "<w:tblLayout w:type=\"fixed\"/>";

    private const string WideCellMargins = "<w:tcMar><w:left w:w=\"300\" w:type=\"dxa\"/><w:right w:w=\"300\" w:type=\"dxa\"/></w:tcMar>";

    private static string WidthTable(string width, string layout, int[] grid, string rows, string gridChange = "") =>
        "<w:tbl><w:tblPr><w:tblW " + width + "/>" + layout + "</w:tblPr><w:tblGrid>" +
        string.Concat(grid.Select(column => "<w:gridCol w:w=\"" + column + "\"/>")) + gridChange + "</w:tblGrid>" + rows + "</w:tbl><w:p/>";

    private static string WidthCell(string width, string text) =>
        "<w:tc><w:tcPr><w:tcW " + width + "/></w:tcPr><w:p><w:r><w:t>" + text + "</w:t></w:r></w:p></w:tc>";

    private static string WidthRow(string properties, int[] widths, string texts, string type = "dxa") =>
        "<w:tr>" + (properties.Length > 0 ? "<w:trPr>" + properties + "</w:trPr>" : "") +
        string.Concat(widths.Select((width, cell) => WidthCell("w:w=\"" + width + "\" w:type=\"" + type + "\"", texts[cell].ToString()))) + "</w:tr>";

    private static string HideWidthRow(string row) => row.Replace("<w:tr>", "<w:tr><w:trPr><w:hidden/></w:trPr>")
        .Replace("<w:p><w:r>", "<w:p><w:pPr><w:rPr><w:vanish/></w:rPr></w:pPr><w:r><w:rPr><w:vanish/></w:rPr>");

    private static IReadOnlyList<PdfLetter> WidthLetters(string body) => ReadWidthPage(body).Letters;

    private static (IReadOnlyList<PdfLetter> Letters, double RightEdge) ReadWidthPage(string body) {
        using WordDocument document = LoadReviewMarkupDocument(body);
        using PdfDocument export = document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false });
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(export.ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        var page = pdf.GetPage(1);
        return (page.Letters.ToArray(), page.Paths.Select(path => path.GetBoundingRectangle()?.Right ?? 0D).DefaultIfEmpty().Max());
    }

    /// <summary>The distances in points between the starts of the cells that hold these letters.</summary>
    private static double[] WidthSteps(string body, string letters) {
        IReadOnlyList<PdfLetter> found = WidthLetters(body);
        double[] starts = letters.Select(name => Assert.Single(found, letter => letter.Value == name.ToString()).StartBaseLine.X).ToArray();
        return starts.Skip(1).Select((start, index) => start - starts[index]).ToArray();
    }

    private static void AssertWidthSteps(double[] expected, double[] actual) {
        Assert.Equal(expected.Length, actual.Length);
        for (int index = 0; index < expected.Length; index++) Assert.Equal(expected[index], actual[index], 0.5D);
    }

    // The stored grid has no say in an automatic table, and neither do the cells' widths give way to it in a fixed one,
    // whether or not a change of the columns is tracked.
    [Theory]
    [InlineData("", "")]
    [InlineData("", "<w:tblPrChange w:id=\"1\" w:author=\"A\"><w:tblPr><w:tblW w:w=\"8000\" w:type=\"dxa\"/></w:tblPr></w:tblPrChange>")]
    [InlineData(FixedColumns, "")]
    public void SaveAsPdf_TrackedColumnsAreLaidOutFromTheCells(string layout, string change) {
        AssertWidthSteps(new[] { 100D }, WidthSteps(WidthTable("w:w=\"0\" w:type=\"auto\"", layout + change, new[] { 3500, 2000 },
            WidthRow("", new[] { 2000, 2000 }, "LR"),
            "<w:tblGridChange w:id=\"2\"><w:tblGrid><w:gridCol w:w=\"2000\"/><w:gridCol w:w=\"4000\"/></w:tblGrid></w:tblGridChange>"), "LR"));
    }

    // When a tracked change made the columns of a table automatic, rows with a change of their own keep the widths of
    // their cells, so a long word breaks there. The other rows already fit their content.
    [Theory]
    [InlineData("<w:trPrChange w:id=\"2\" w:author=\"A\"><w:trPr/></w:trPrChange>", true)]
    [InlineData("<w:ins w:id=\"2\" w:author=\"A\"/>", false)]
    [InlineData("", false)]
    public void SaveAsPdf_ChangedRowsOfAFormerlyFixedTableKeepTheWidthsOfTheirCells(string rowProperties, bool keeps) {
        string row = WidthRow(rowProperties, new[] { 2000, 2000 }, "LR").Replace(">L<", ">L" + new string('n', 30) + "<");
        double step = Assert.Single(WidthSteps(WidthTable("w:w=\"0\" w:type=\"auto\"",
            "<w:tblPrChange w:id=\"1\" w:author=\"A\"><w:tblPr><w:tblW w:w=\"0\" w:type=\"auto\"/>" + FixedColumns + "</w:tblPr></w:tblPrChange>",
            new[] { 2000, 2000 }, row), "LR"));
        if (keeps) Assert.Equal(100D, step, 0.5D);
        else Assert.InRange(step, 150D, 300D);
    }

    // Percentages that come to more than the whole table are used up in column order. The last column keeps its margins
    // and a point of text, and the others give up equal parts for it.
    [Theory]
    [InlineData(3000, 3000, 1000, 234.2D, 154.1D)]
    [InlineData(5000, 5000, 5000, 376.5D, 11.8D)]
    public void SaveAsPdf_ColumnPercentagesBeyondTheTableAreUsedUpInOrder(int first, int second, int third, double firstStep, double secondStep) {
        AssertWidthSteps(new[] { firstStep, secondStep }, WidthSteps(WidthTable("w:w=\"8000\" w:type=\"dxa\"", FixedColumns, new[] { 1000, 2000, 3000 },
            WidthRow("", new[] { first, second, third }, "ABC", "pct")), "ABC"));
    }

    // The first column in reading order has the first claim, so a right-to-left table uses its percentages up from the right.
    [Theory]
    [InlineData("3000,3000,1000", 11.8D, 154.1D)]
    [InlineData("1000,3000,3000", 80D, 240D)]
    [InlineData("4000,0,4000", 77.6D, 11.8D)]
    public void SaveAsPdf_RightToLeftPercentagesAreUsedUpFromTheRight(string shares, double lastWidth, double middleWidth) {
        string row = WidthRow("", shares.Split(',').Select(int.Parse).ToArray(), "ABC", "pct").Replace("w:w=\"0\" w:type=\"pct\"", "w:w=\"0\" w:type=\"auto\"");
        AssertWidthSteps(new[] { lastWidth, middleWidth }, WidthSteps(WidthTable("w:w=\"8000\" w:type=\"dxa\"", FixedColumns, new[] { 1000, 2000, 3000 }, row)
            .Replace("<w:tblPr>", "<w:tblPr><w:bidiVisual/>"), "CBA"));
    }

    // A hidden row isn't shown, but the widths of its cells count, also for the tables that share columns with its own. Its text doesn't.
    [Theory]
    [InlineData(FixedColumns, false, "dxa", 175D)]
    [InlineData(FixedColumns, true, "dxa", 175D)]
    [InlineData("", false, "dxa", 175D)]
    [InlineData(FixedColumns, false, "pct", 280D)]
    [InlineData("", false, "pct", 280D)]
    public void SaveAsPdf_HiddenRowsSizeTheColumns(string layout, bool ownTable, string type, double step) {
        string hidden = HideWidthRow(WidthRow("", new[] { 3500, 1500 }, "XY", type))
            .Replace(">X<", ">X" + new string('m', 40) + "<"), shown = WidthRow("", new[] { 2000, 3000 }, "AB", type);
        string width = type == "pct" ? "w:w=\"8000\" w:type=\"dxa\"" : "w:w=\"0\" w:type=\"auto\"";
        string body = ownTable
            ? WidthTable(width, layout, new[] { 700, 700 }, hidden + WidthRow("", new[] { 1500, 1500 }, "CD")).Replace("</w:tbl><w:p/>", "</w:tbl>") +
                WidthTable(width, layout, new[] { 700, 700 }, shown)
            : WidthTable(width, layout, new[] { 700, 700 }, shown + hidden);
        AssertWidthSteps(new[] { step }, WidthSteps(body, "AB"));
    }

    // Word sizes the tables of a header for the section that has it. A section that takes it over shows the same columns beside text
    // of another width, and one with a reference of its own sizes them again.
    [Theory]
    [InlineData(false, 259.2D, 187.2D)]
    [InlineData(true, 324D, 234D)]
    public void SaveAsPdf_InheritedHeaderTablesKeepTheWidthOfTheirSection(bool joined, double wide, double narrow) {
        string Section(string reference, int width) => "<w:p><w:pPr><w:sectPr>" + reference + "<w:pgSz w:w=\"" + width + "\" w:h=\"12240\"/><w:pgMar w:top=\"2880\" " +
            "w:right=\"1440\" w:bottom=\"1440\" w:left=\"1440\" w:header=\"720\" w:footer=\"720\" w:gutter=\"0\"/></w:sectPr></w:pPr></w:p>";
        string Table(int first, int second, string texts) => WidthTable("w:w=\"5000\" w:type=\"pct\"", FixedColumns, new[] { 700, 700 }, WidthRow("", new[] { first, second }, texts));
        string header = Table(2000, 3000, "AB");
        if (joined) header = header.Replace("</w:tbl><w:p/>", "</w:tbl>") + Table(3000, 2000, "CD");
        using WordDocument document = LoadSilentOmissionDocument(Section("<w:headerReference w:type=\"default\" r:id=\"rIdSilentHeader\"/>", 15840) + Section("", 12240) + "<w:p/>",
            "", "<w:hdr " + SilentOmissionNamespaces + ">" + header + "</w:hdr>", null);
        using PdfDocument export = document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false });
        using PdfPigDocument pdf = PdfPigDocument.Open(export.ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        double[] steps = pdf.GetPages().Select(page => page.Letters.First(letter => letter.Value == "B").StartBaseLine.X - page.Letters.First(letter => letter.Value == "A").StartBaseLine.X).ToArray();
        AssertWidthSteps(new[] { wide, wide, narrow }, steps);
    }

    // Percentages of fixed columns settle from left to right too: a merged cell adds only what it asks for beyond the columns
    // before its last one. A column that ends up with nothing holds no text of the rows that leave it out.
    [Theory]
    [InlineData(3648, 126.4D)]
    [InlineData(2000, 126.4D)]
    public void SaveAsPdf_MergedPercentagesOfAFixedTableSettleFromLeftToRight(int second, double firstStep) {
        string merged = WidthRow("", new[] { 1352, 3648 }, "AB", "pct").Replace("\"3648\" w:type=\"pct\"/>", "\"3648\" w:type=\"pct\"/><w:gridSpan w:val=\"2\"/>");
        string table = WidthTable("w:w=\"5000\" w:type=\"pct\"", FixedColumns, new[] { 800, 800, 800 },
            merged + WidthRow("<w:gridAfter w:val=\"1\"/>", new[] { 1352, second }, "CD", "pct"));
        AssertWidthSteps(new[] { firstStep }, WidthSteps(table, "AB"));
        AssertWidthSteps(new[] { firstStep }, WidthSteps(table, "CD"));
    }

    // Cells of a fixed table that ask for too much shrink by what they have beyond their margins and a point of text. Growing widens the whole cells.
    [Theory]
    [InlineData(6000, 39.5D, 112.1D)]
    [InlineData(9000, 56.3D, 168.7D)]
    public void SaveAsPdf_FixedColumnsKeepTheirMarginsWhenTheyShrink(int width, double firstStep, double secondStep) {
        AssertWidthSteps(new[] { firstStep, secondStep }, WidthSteps(WidthTable("w:w=\"" + width + "\" w:type=\"dxa\"", FixedColumns, new[] { 800, 800, 800 },
            WidthRow("", new[] { 1000, 3000, 4000 }, "ABC")), "ABC"));
    }

    // Columns that every row leaves out take nothing of the table's width. Ones that a cell of another row uses take the width left out like that of a cell.
    [Fact]
    public void SaveAsPdf_ColumnsThatAllRowsLeaveOutTakeNoRoom() {
        int[] widths = { 1000, 3000, 4000 };
        string after = "<w:gridAfter w:val=\"1\"/><w:wAfter w:w=\"3000\" w:type=\"dxa\"/>", before = "<w:gridBefore w:val=\"1\"/><w:wBefore w:w=\"1500\" w:type=\"dxa\"/>";
        string Table(string rows) => WidthTable("w:w=\"8000\" w:type=\"dxa\"", FixedColumns, new[] { 800, 800, 800, 800 }, rows);

        AssertWidthSteps(new[] { 50D, 150D }, WidthSteps(Table(WidthRow(after, widths, "ABC")), "ABC"));
        AssertWidthSteps(new[] { 50D, 150D }, WidthSteps(Table(WidthRow(before, widths, "ABC")), "ABC"));
        AssertWidthSteps(new[] { 64D, 43.3D, 125.8D }, WidthSteps(Table(
            WidthRow("", new[] { 500, 1000, 3000, 4000 }, "ABCD") + WidthRow(before, widths, "xyz")), "ABCD"));
    }

    // The columns at the start that no row uses move the table in by their stored width, or a quarter of an inch where they have none.
    // An indent of the table or another alignment takes the place of that.
    [Theory]
    [InlineData("", 800, 40D)]
    [InlineData("", 0, 18D)]
    [InlineData("<w:tblInd w:w=\"0\" w:type=\"dxa\"/>", 800, 0D)]
    [InlineData("<w:jc w:val=\"center\"/>", 800, 0D)]
    public void SaveAsPdf_ColumnsLeftOutAtTheStartMoveTheTableIn(string placement, int stored, double offset) {
        double Start(string row) => WidthLetters(WidthTable("w:w=\"0\" w:type=\"auto\"", placement + FixedColumns, new[] { stored, 800, 800 }, row))
            .Single(letter => letter.Value == "A").StartBaseLine.X;
        int[] widths = { 2000, 2000 };
        Assert.Equal(offset, Start(WidthRow("<w:gridBefore w:val=\"1\"/><w:wBefore w:w=\"2000\" w:type=\"dxa\"/>", widths, "AB")) - Start(WidthRow("", widths, "AB")), 0.5D);
    }

    // Fixed tables in a row count the room that their rows leave out, and a width of zero, like a single table does.
    [Fact]
    public void SaveAsPdf_FixedTablesInARowShareTheRoomTheyLeaveOut() {
        string Table(string rows, string width = "w:w=\"0\" w:type=\"auto\"") => WidthTable(width, FixedColumns, new[] { 1000, 1000, 1000 }, rows);
        string Join(string first, string second) => first.Replace("</w:tbl><w:p/>", "</w:tbl>") + second;
        string before = "<w:gridBefore w:val=\"1\"/><w:wBefore w:w=\"2000\" w:type=\"dxa\"/>", after = "<w:gridAfter w:val=\"1\"/><w:wAfter w:w=\"2000\" w:type=\"dxa\"/>";

        string leading = Join(Table(WidthRow(before, new[] { 2000, 4000 }, "AB")), Table(WidthRow(before, new[] { 4000, 2000 }, "CD")));
        AssertWidthSteps(new[] { 200D, -200D, 200D }, WidthSteps(leading, "ABCD"));
        string used = Join(Table(WidthRow("", new[] { 1500, 2000, 4000 }, "ABE")), Table(WidthRow(before, new[] { 4000, 2000 }, "CD")));
        AssertWidthSteps(new[] { 100D, 200D, -200D, 200D }, WidthSteps(used, "ABECD"));

        string trailing = Join(Table(WidthRow(after, new[] { 1000, 1000 }, "AB"), "w:w=\"8000\" w:type=\"dxa\""), Table(WidthRow("", new[] { 1000, 1000, 1000 }, "CDE")));
        AssertWidthSteps(new[] { 100D, 100D }, WidthSteps(trailing, "CDE"));

        string zero = WidthRow("", new[] { 2000, 0, 2000 }, "ABC"), other = WidthRow("", new[] { 2000, 0, 2000 }, "DEF");
        AssertWidthSteps(new[] { 100D, 11.8D }, WidthSteps(Table(zero), "ABC"));
        AssertWidthSteps(new[] { 100D, 11.8D }, WidthSteps(Join(Table(zero), Table(other)), "ABC"));
        // A cell without a width counts with its stored column.
        AssertWidthSteps(new[] { 100D, 50D }, WidthSteps(Join(Table(zero), Table(other.Replace("w:w=\"0\" w:type=\"dxa\"", "w:w=\"0\" w:type=\"auto\""))), "ABC"));
    }

    // Percentages and absolute widths side by side: hidden rows count there too, and a merged cell gives what it asks for
    // beyond its columns to the last of them.
    [Theory]
    [InlineData(2, 3500, 280D)]
    [InlineData(3, 4000, 320D)]
    public void SaveAsPdf_HiddenPercentagesCountBesideAbsoluteWidths(int columns, int share, double lastStart) {
        string row = "<w:tr>" + WidthCell("w:w=\"" + share + "\" w:type=\"pct\"/>" +
            "<w:gridSpan w:val=\"" + (columns - 1) + "\"", "X") + WidthCell("w:w=\"1000\" w:type=\"dxa\"", "Y") + "</w:tr>";
        string shown = columns == 3 ? WidthRow("", new[] { 1250, 1250, 2500 }, "ABC", "pct") : WidthRow("", new[] { 1250, 3750 }, "AC", "pct");
        foreach (string other in new[] { row, HideWidthRow(row) })
            AssertWidthSteps(new[] { lastStart }, WidthSteps(WidthTable("w:w=\"8000\" w:type=\"dxa\"", FixedColumns, Enumerable.Repeat(2000, columns).ToArray(), shown + other), "AC"));
    }

    // The column edges of a fixed table settle from left to right, each at the widest cell that ends there. An edge that
    // only merged cells have takes what they ask for beyond the columns before it.
    [Fact]
    public void SaveAsPdf_MergedCellsOfAFixedTablePlaceTheirOwnEdges() {
        string Merged(string row) => row.Replace(" w:type=\"dxa\"/></w:tcPr>", " w:type=\"dxa\"/><w:gridSpan w:val=\"2\"/></w:tcPr>");
        string first = WidthRow("", new[] { 1000, 3000, 1000 }, "ABC").Replace("3000\" w:type=\"dxa\"/>", "3000\" w:type=\"dxa\"/><w:gridSpan w:val=\"2\"/>");
        string table = WidthTable("w:w=\"0\" w:type=\"auto\"", FixedColumns, new[] { 800, 800, 800, 800 }, first + Merged(WidthRow("", new[] { 1200, 5000 }, "DE")));
        AssertWidthSteps(new[] { 50D, 150D }, WidthSteps(table, "ABC"));
        AssertWidthSteps(new[] { 60D }, WidthSteps(table, "DE"));
    }

    // Fixed tables that follow each other directly settle their edges together where their stored grids meet, and the first
    // one's width holds for all. Another style, or a paragraph between them, keeps them apart.
    [Theory]
    [InlineData("", "", 0, 150D, 150D)]
    [InlineData("", "", 8000, 160D, 160D)]
    [InlineData("<w:tblStyle w:val=\"Other\"/>", "", 0, 100D, 150D)]
    [InlineData("", "<w:p/>", 0, 100D, 150D)]
    public void SaveAsPdf_FixedTablesInARowShareTheirColumns(string style, string between, int width, double firstStep, double secondStep) {
        string First(int total) => WidthTable("w:w=\"" + total + "\" w:type=\"" + (total > 0 ? "dxa" : "auto") + "\"", FixedColumns, new[] { 700, 700 }, WidthRow("", new[] { 2000, 3000 }, "AB"));
        string second = WidthTable("w:w=\"0\" w:type=\"auto\"", FixedColumns, new[] { 700, 700, 700 }, WidthRow("", new[] { 3000, 1500, 1500 }, "CDE"))
            .Replace("<w:tblPr>", "<w:tblPr>" + style);
        string body = First(width).Replace("</w:tbl><w:p/>", "</w:tbl>") + between + second;
        AssertWidthSteps(new[] { firstStep }, WidthSteps(body, "AB"));
        AssertWidthSteps(new[] { secondStep }, WidthSteps(body, "CD"));
    }

    // Percentages in any of these tables decide over widths in points, like those in any row of a single table.
    [Theory]
    [InlineData(8000, 2000, 4000, 3500, 1500, 280D)]
    [InlineData(8000, 2000, 4000, 1500, 1000, 240D)]
    [InlineData(32700, 2000, 4000, 3500, 1500, 1108.8D)]
    [InlineData(0, 1000, 3000, 3000, 2000, 225D)]
    [InlineData(0, 1000, 2000, 3500, 3500, 105D)]
    public void SaveAsPdf_PercentagesSetTheColumnsOfFixedTablesInARow(int width, int first, int second, int firstShare, int secondShare, double step) {
        string Table(string row) => WidthTable("w:w=\"" + width + "\" w:type=\"" + (width > 0 ? "dxa" : "auto") + "\"", FixedColumns, new[] { 3000, 3000 }, row);
        string points = Table(WidthRow("", new[] { first, second }, "AB")), shares = Table(WidthRow("", new[] { firstShare, secondShare }, "CD", "pct"));
        foreach (string body in new[] { points.Replace("</w:tbl><w:p/>", "</w:tbl>") + shares, shares.Replace("</w:tbl><w:p/>", "</w:tbl>") + points }) {
            AssertWidthSteps(new[] { step }, WidthSteps(body, "AB"));
            AssertWidthSteps(new[] { step }, WidthSteps(body, "CD"));
        }
    }

    // They settle the shared columns by the rules of a single table, also for merged cells and where they come to more than the whole.
    [Theory]
    [InlineData("1250,1250,2500", "4000,1000", 100D, 220D, 320D)]
    [InlineData("3000,3000,1000", "3000,3000,1000", 234.1D, 154.1D, 388.2D)]
    public void SaveAsPdf_PercentagesOfFixedTablesInARowFollowTheRulesOfOneTable(string shares, string others, double firstStep, double secondStep, double last) {
        int[] second = others.Split(',').Select(int.Parse).ToArray();
        string row = WidthRow("", second, "DEF", "pct");
        if (second.Length == 2) row = row.Replace("w:w=\"4000\" w:type=\"pct\"/>", "w:w=\"4000\" w:type=\"pct\"/><w:gridSpan w:val=\"2\"/>");
        string Table(string rows) => WidthTable("w:w=\"8000\" w:type=\"dxa\"", FixedColumns, new[] { 2000, 2000, 2000 }, rows);
        string body = Table(WidthRow("", shares.Split(',').Select(int.Parse).ToArray(), "ABC", "pct")).Replace("</w:tbl><w:p/>", "</w:tbl>") + Table(row);
        AssertWidthSteps(new[] { firstStep, secondStep }, WidthSteps(body, "ABC"));
        AssertWidthSteps(new[] { last }, WidthSteps(body, second.Length == 2 ? "DE" : "DF"));
    }

    // No stored grid stops an export, wherever its columns without a width are.
    [Theory]
    [InlineData("1000,0", "dxa")]
    [InlineData("0,1000", "dxa")]
    [InlineData("0,0", "dxa")]
    [InlineData("1000,0,1000", "dxa")]
    [InlineData("0,0,1000", "dxa")]
    [InlineData("1000,0,0", "dxa")]
    [InlineData("1000,0", "pct")]
    [InlineData("0,1000", "pct")]
    [InlineData("0,0", "pct")]
    [InlineData("1000,0,1000", "pct")]
    [InlineData("0,0,1000", "pct")]
    [InlineData("1000,0,0", "pct")]
    public void SaveAsPdf_FixedTablesInARowTakeColumnsWithoutAStoredWidth(string columns, string type) {
        int[] grid = columns.Split(',').Select(int.Parse).ToArray();
        int[] Widths(params int[] values) => values.Take(grid.Length).ToArray();
        string Table(string rows) => WidthTable("w:w=\"0\" w:type=\"auto\"", FixedColumns, grid, rows).Replace("</w:tbl><w:p/>", "</w:tbl>");
        string body = Table(WidthRow("", Widths(2000, 1000, 3000), "ABC")) + Table(WidthRow("", Widths(2500, 2500, 1000), "DEF", type)) +
            Table(WidthRow("<w:gridBefore w:val=\"1\"/>", Widths(2000, 1000).Skip(1).ToArray(), "G")) +
            Table(WidthRow("<w:gridAfter w:val=\"" + (grid.Length - 1) + "\"/><w:wAfter w:w=\"500\" w:type=\"dxa\"/>", new[] { 1000 }, "H")) + "<w:p/>";
        string texts = "ABC".Substring(0, grid.Length) + "DEF".Substring(0, grid.Length) + "GH";
        IReadOnlyList<PdfLetter> letters = WidthLetters(body);
        foreach (char text in texts) Assert.Single(letters, letter => letter.Value == text.ToString());
    }

    // The margins that a cell of one of them sets itself widen the shared column for all, also when it is merged or the first
    // table's own width leaves the other columns less.
    [Theory]
    [InlineData(0, false, false)]
    [InlineData(0, true, false)]
    [InlineData(0, false, true)]
    [InlineData(4100, false, false)]
    public void SaveAsPdf_FixedTablesInARowShareTheRoomForCellMargins(int width, bool first, bool merged) {
        string Table(string texts, int total, bool wide) {
            string row = WidthRow("", new[] { 2000, 100, 2000 }, texts);
            string cell = "w:w=\"100\" w:type=\"dxa\"/>";
            row = row.Replace(cell, cell + (merged ? "<w:gridSpan w:val=\"2\"/>" : "") + (wide ? WideCellMargins : ""));
            return WidthTable("w:w=\"" + total + "\" w:type=\"" + (total > 0 ? "dxa" : "auto") + "\"", FixedColumns,
                merged ? new[] { 2000, 50, 50, 2000 } : new[] { 2000, 100, 2000 }, row);
        }
        string body = Table("ABC", width, first).Replace("</w:tbl><w:p/>", "</w:tbl>") + Table("DEF", 0, !first);
        const double step = 31D;
        double other = width > 0 ? (width / 20D - step) / 2D : 100D;
        AssertWidthSteps(new[] { other + step }, WidthSteps(body, "AC"));
        AssertWidthSteps(new[] { other + step }, WidthSteps(body, "DF"));
    }

    // Word lays nothing out further than 22 inches from the start of the text. The column that crosses that edge gets what is left.
    [Fact]
    public void SaveAsPdf_FixedColumnsEndAtTheWidestPage() {
        AssertWidthSteps(new[] { 1000D, 572.2D }, WidthSteps(WidthTable("w:w=\"0\" w:type=\"auto\"", FixedColumns, new[] { 800, 800, 800 },
            WidthRow("", new[] { 20000, 15000, 2000 }, "ABC")), "ABC"));
        // The margins and text of a cell whose column has no width count too, also in tables that share their columns.
        string Table(string texts) => WidthTable("w:w=\"0\" w:type=\"auto\"", FixedColumns, new[] { 0, 10, 700 },
            WidthRow("", new[] { 0, 31444, 236 }, texts).Replace("w:w=\"0\" w:type=\"dxa\"", "w:w=\"0\" w:type=\"auto\""));
        AssertWidthSteps(new[] { 1572.2D }, WidthSteps(Table("ABC").Replace("</w:tbl><w:p/>", "</w:tbl>") + Table("DEF"), "AC"));
        // Merged cells over a column of a point or less keep their own margins, and the last column still ends at that edge.
        string Merge(string row, int width, string margins = "") =>
            row.Replace("w:w=\"" + width + "\" w:type=\"dxa\"/>", "w:w=\"" + width + "\" w:type=\"dxa\"/><w:gridSpan w:val=\"2\"/>" + margins);
        string merged = WidthTable("w:w=\"0\" w:type=\"auto\"", FixedColumns, new[] { 20000, 11440, 10, 10 },
            Merge(WidthRow("", new[] { 20000, 11440, 20 }, "ABC"), 20, WideCellMargins) + Merge(WidthRow("", new[] { 20000, 11450, 10 }, "DEF"), 11450));
        AssertWidthSteps(new[] { 1000D, 562.6D }, WidthSteps(merged, "ABC"));
        AssertWidthSteps(new[] { 1000D, 572.2D }, WidthSteps(merged, "DEF"));
        // The merged text fills the cell up to its margin before it wraps, and the border on the right is at 22 inches.
        const string border = "<w:tblBorders><w:right w:val=\"single\" w:sz=\"4\"/></w:tblBorders>";
        (IReadOnlyList<PdfLetter> letters, double right) = ReadWidthPage(merged.Replace(FixedColumns, border + FixedColumns)
            .Replace(">E<", ">E" + string.Concat(Enumerable.Repeat(" i", 400)) + "<"));
        double start = Assert.Single(letters, letter => letter.Value == "D").StartBaseLine.X - 5.4D;
        PdfLetter first = Assert.Single(letters, letter => letter.Value == "E");
        double end = letters.Where(letter => letter.Value == "i" && Math.Abs(letter.StartBaseLine.Y - first.StartBaseLine.Y) < 1D).Max(letter => letter.EndBaseLine.X);
        Assert.InRange(end - start, 1572.2D - 5.4D - 8D, 1572.2D - 5.4D + .5D);
        Assert.Equal(1584D, right - start, 1D);
        merged = WidthTable("w:w=\"0\" w:type=\"auto\"", FixedColumns, new[] { 20000, 11440, 20, 700 },
            Merge(WidthRow("", new[] { 20000, 11460, 700 }, "ABC"), 11460) + Merge(WidthRow("", new[] { 20000, 11440, 720 }, "DEF"), 720));
        AssertWidthSteps(new[] { 1000D, 572.2D }, WidthSteps(merged, "ABC"));
        AssertWidthSteps(new[] { 1000D, 572D }, WidthSteps(merged, "DEF"));
    }

    // A table's own width ends there too, before its columns share it. One of more than two bytes counts as automatic.
    [Theory]
    [InlineData("w:w=\"31000\" w:type=\"dxa\"", 4000, "pct", 830.4D)]
    [InlineData("w:w=\"31000\" w:type=\"dxa\"", 4000, "dxa", 830.4D)]
    [InlineData("w:w=\"32767\" w:type=\"dxa\"", 0, "pct", 950.4D)]
    [InlineData("w:w=\"32767\" w:type=\"pct\"", 0, "pct", 950.4D)]
    [InlineData("w:w=\"40000\" w:type=\"dxa\"", 0, "pct", 17.7D)]
    [InlineData("w:w=\"40000\" w:type=\"dxa\"", 0, "dxa", 150D)]
    public void SaveAsPdf_FixedTableWidthEndsAtTheWidestPage(string width, int indent, string type, double step) =>
        AssertWidthSteps(new[] { step }, WidthSteps(WidthTable(width, "<w:tblInd w:w=\"" + indent + "\" w:type=\"dxa\"/>" + FixedColumns,
            new[] { 800, 800 }, WidthRow("", new[] { 3000, 2000 }, "AB", type)), "AB"));

    // Long words widen an automatic table up to the end of the text. A table whose own width already passes it grows without that limit.
    [Theory]
    [InlineData(9360, 0, false)]
    [InlineData(9400, 0, true)]
    [InlineData(9360, 300, true)]
    [InlineData(9700, -400, false)]
    public void SaveAsPdf_AutomaticTablePastTheTextGrowsWithItsWords(int width, int indent, bool grows) {
        string word = new string('m', 30);
        IReadOnlyList<PdfLetter> letters = WidthLetters(WidthTable("w:w=\"" + width + "\" w:type=\"dxa\"", "<w:tblInd w:w=\"" + indent + "\" w:type=\"dxa\"/>",
            new[] { 4000, 4000 }, WidthRow("", new[] { 4000, 4000 }, "AB").Replace(">A<", ">A" + word + "<").Replace(">B<", ">B" + word + "<")));
        List<double> lines = letters.Where(letter => letter.Value == "m").Select(letter => Math.Round(letter.StartBaseLine.Y)).ToList();
        Assert.Equal(60, lines.Count);
        Assert.Equal(grows, lines.Distinct().Count() == 1);
    }

    // Such a table stops growing 22 inches from the start of the text, and its columns share what is left.
    [Fact]
    public void SaveAsPdf_AutomaticTablePastTheTextEndsAtTheWidestPage() {
        string row = WidthRow("", new[] { 3000, 3000, 3000 }, "ABC");
        foreach (string name in new[] { "A", "B", "C" }) row = row.Replace(">" + name + "<", ">" + name + new string('m', 200) + "<");
        string body = WidthTable("w:w=\"9400\" w:type=\"dxa\"", "", new[] { 3000, 3000, 3000 }, row);
        AssertWidthSteps(new[] { 528D, 528D }, WidthSteps(body, "ABC"));
    }

    // Before Word 2013 layout, a table with a percentage width hangs its first cell margin out of the text and takes that room
    // from both outer margins. Borders count only where half of one is wider than the margin.
    [Theory]
    [InlineData(4, 108, 108)]
    [InlineData(48, 108, 108)]
    [InlineData(48, 0, 60)]
    public void SaveAsPdf_OlderPercentageTableHangsItsMarginsOutOfTheText(int border, int margin, int room) {
        string frame = "<w:tblInd w:w=\"0\" w:type=\"dxa\"/><w:tblCellMar><w:left w:w=\"" + margin + "\" w:type=\"dxa\"/><w:right w:w=\"" + margin + "\" w:type=\"dxa\"/></w:tblCellMar>";
        string borders = "<w:tblBorders>" + string.Concat(new[] { "top", "left", "bottom", "right", "insideH", "insideV" }.Select(side => "<w:" + side + " w:val=\"single\" w:sz=\"" + border + "\"/>")) + "</w:tblBorders>";
        string Table(string spacing, string texts, string type = "pct") => WidthTable("w:w=\"5000\" w:type=\"pct\"", spacing + borders + FixedColumns + frame, new[] { 800, 800 },
            WidthRow("", new[] { 2500, 2500 }, texts, type));
        PdfPigDocument Render(string spacing) => RenderTextFlow(Table(spacing, "AB"), "", compatibilityMode: 14);
        using PdfPigDocument pdf = Render("");
        Assert.Equal(72D, TextFlowWord(pdf, "A").X, 1D);
        Assert.Equal((9026D + 2D * room) / 40D, TextFlowWord(pdf, "B").X - TextFlowWord(pdf, "A").X, 0.5D);
        // Tables in a row share that width.
        using PdfPigDocument joined = RenderTextFlow(Table("", "AB", "dxa").Replace("</w:tbl><w:p/>", "</w:tbl>") + Table("", "CD", "dxa"), "", compatibilityMode: 14);
        Assert.Equal((9026D + 2D * room) / 40D, TextFlowWord(joined, "D").X - TextFlowWord(joined, "C").X, 0.5D);
        // Zero cell spacing gives every cell borders of its own but leaves the text at the margin, give or take half a border.
        using PdfPigDocument spaced = Render("<w:tblCellSpacing w:w=\"0\" w:type=\"dxa\"/>");
        Assert.InRange(TextFlowWord(spaced, "A").X, 72D - border / 16D - 1D, 73D);
    }

    // While formatting changes are shown, a cell whose text direction was removed still shows its text turned.
    [Theory]
    [InlineData("", true)]
    [InlineData("<w:textDirection w:val=\"lrTb\"/>", false)]
    public void SaveAsPdf_RemovedTextDirectionStaysVisibleWhileTheChangeIsTracked(string direction, bool turned) {
        string cell = WidthCell("w:w=\"2000\" w:type=\"dxa\"", "T").Replace("</w:tcPr>", direction +
            "<w:tcPrChange w:id=\"1\" w:author=\"A\"><w:tcPr><w:tcW w:w=\"2000\" w:type=\"dxa\"/><w:textDirection w:val=\"btLr\"/></w:tcPr></w:tcPrChange></w:tcPr>");
        PdfLetter letter = Assert.Single(WidthLetters(WidthTable("w:w=\"0\" w:type=\"auto\"", FixedColumns, new[] { 2000 },
            "<w:tr><w:trPr><w:trHeight w:val=\"1000\"/></w:trPr>" + cell + "</w:tr>")), item => item.Value == "T");
        Assert.Equal(turned, letter.TextOrientation != UglyToad.PdfPig.Content.TextOrientation.Horizontal);
    }
}
