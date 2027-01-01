using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests;

// Column widths, row positions and page breaks that Word gives to a table. The expected values follow from Word's rules
// and don't depend on the font. The page has 451.3 points between its margins, and cells have side margins of 5.4 points.
public partial class Word {
    private const double FitTextWidth = 9026 / 20D, FitCellMargins = 10.8D;

    // The first column has an authored width of 100 points. The grid stored in the file says something else.
    [Theory]
    [InlineData(2000, 6000)]
    [InlineData(6000, 2000)]
    public void SaveAsPdf_AutomaticTableTakesItsWidthsFromTheCellsAndNotFromTheStoredGrid(int first, int second) {
        using PdfPigDocument pdf = RenderTextFlow(FitTable(0, new[] { first, second }, "<w:tr>" + FitCell("One", "<w:tcW w:w=\"2000\" w:type=\"dxa\"/>") + FitCell("Two " + Words(200), "") + "</w:tr>"), "");
        Assert.Equal(100D, TextFlowWord(pdf, "Two").X - TextFlowWord(pdf, "One").X, 1);
    }

    // Until a change of the columns is accepted, the grid holds the widths Word shows.
    [Fact]
    public void SaveAsPdf_AutomaticTableWithATrackedGridChangeKeepsItsStoredGrid() {
        using PdfPigDocument pdf = RenderTextFlow(FitTable(0, new[] { 3000, 4000 }, "<w:tr>" + FitCell("One", "<w:tcW w:w=\"2000\" w:type=\"dxa\"/>") + FitCell("Two", "<w:tcW w:w=\"2000\" w:type=\"dxa\"/>") + "</w:tr>",
            "<w:tblGridChange w:id=\"1\"><w:tblGrid><w:gridCol w:w=\"2000\"/><w:gridCol w:w=\"2000\"/></w:tblGrid></w:tblGridChange>"), "");
        Assert.Equal(150D, TextFlowWord(pdf, "Two").X - TextFlowWord(pdf, "One").X, 1);
    }

    // Unwrapped, both columns would fit alone but not together. They share the room beyond their longest words in
    // proportion to how much their text exceeds those words.
    [Fact]
    public void SaveAsPdf_AutomaticColumnsShareTheLineByWhatTheirTextExceedsItsLongestWord() {
        using PdfPigDocument pdf = RenderTextFlow(FitTable(0, new[] { 4000, 4000 }, "<w:tr>" +
            FitCell("i " + Words(15), "") + FitCell("j " + Words(30), "") + "</w:tr>"), "");
        var letters = pdf.GetPage(1).Letters;
        double Width(string value) => letters.First(letter => letter.Value == value).Width;
        double Excess(string first, int words) => Width(first) + (words - 1) * Width("w") + words * Width(" ");
        double word = Width("w") + FitCellMargins, left = Excess("i", 15), right = Excess("j", 30);
        Assert.InRange(FitColumn(pdf, "i", "j") - word - (FitTextWidth - 2D * word) * left / (left + right), -.2D, .2D);
    }

    // The caller's own table style bounds the columns that their content would make narrower or wider.
    [Theory]
    [InlineData(100D, null, 0, 100D)]
    [InlineData(null, 60D, 8000, 60D)]
    [InlineData(100D, 120D, 8000, 120D)]
    [InlineData(null, null, 8000, 200D)]
    public void SaveAsPdf_AutomaticColumnsKeepTheBoundsOfTheCallersTableStyle(double? smallest, double? largest, int tableWidth, double expected) {
        static List<OfficeLength?>? Bound(double? points) => points.HasValue ? new List<OfficeLength?> { OfficeLength.Points(points.Value) } : null;
        using PdfPigDocument pdf = RenderTextFlow(FitTable(tableWidth, new[] { 4000, 4000 }, "<w:tr>" + FitCell("i", "") + FitCell("j", "") + "</w:tr>"), "",
            tableStyle: new OfficeIMO.Pdf.PdfTableStyle { AutoFitColumns = true, ColumnMinWidths = Bound(smallest), ColumnMaxWidths = Bound(largest) });
        // The two letters are not equally wide in every font.
        Assert.Equal(expected, FitColumn(pdf, "i", "j"), 2D);
    }

    // The caller's own column widths hold whatever the document and the content ask for, also while a change of the
    // columns is tracked. A column left open takes what it needs.
    [Theory]
    [InlineData(0, "", 100D, 40D)]
    [InlineData(8000, "", 100D, 40D)]
    [InlineData(0, "<w:tcW w:w=\"4000\" w:type=\"dxa\"/>", 100D, 40D)]
    [InlineData(0, "<w:tcW w:w=\"2500\" w:type=\"pct\"/>", 100D, 40D)]
    [InlineData(0, "", 60D, null)]
    [InlineData(0, "", 100D, 40D, true)]
    [InlineData(0, "", 60D, null, true)]
    public void SaveAsPdf_AutomaticColumnsTakeTheWidthsOfTheCallersTableStyle(int tableWidth, string cell, double first, double? second, bool trackedGrid = false) {
        using PdfPigDocument pdf = RenderTextFlow(FitTable(tableWidth, new[] { 4000, 4000, 1000 }, "<w:tr>" + FitCell("i", cell) + FitCell("j", cell) + FitCell("k", "") + "</w:tr>",
            trackedGrid ? "<w:tblGridChange w:id=\"1\"><w:tblGrid><w:gridCol w:w=\"3000\"/><w:gridCol w:w=\"3000\"/><w:gridCol w:w=\"3000\"/></w:tblGrid></w:tblGridChange>" : ""), "",
            tableStyle: new OfficeIMO.Pdf.PdfTableStyle { AutoFitColumns = true, ColumnWidths = new List<OfficeLength?> { OfficeLength.Points(first), second.HasValue ? OfficeLength.Points(second.Value) : null } });
        double content = pdf.GetPage(1).Letters.First(letter => letter.Value == "j").Width + FitCellMargins;
        Assert.Equal(first, FitColumn(pdf, "i", "j"), .1D);
        Assert.InRange(FitColumn(pdf, "j", "k") - (second ?? content), -.2D, .2D);
    }

    // The second column's word is wider than the page. It breaks; the caller's width or smallest width stays.
    [Theory]
    [InlineData(true, "i")]
    [InlineData(false, "iwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwwww")]
    public void SaveAsPdf_AutomaticColumnsBreakWordsBeforeTheyShrinkBelowTheCallersWidths(bool set, string text) {
        var widths = new List<OfficeLength?> { OfficeLength.Points(200D) };
        using PdfPigDocument pdf = RenderTextFlow(FitTable(0, new[] { 4000, 4000 }, "<w:tr>" + FitCell(text, "") + FitCell("j" + new string('w', 2000), "") + "</w:tr>"), "",
            tableStyle: new OfficeIMO.Pdf.PdfTableStyle { AutoFitColumns = true, ColumnWidths = set ? widths : null, ColumnMinWidths = set ? null : widths });
        Assert.InRange(FitColumn(pdf, "i", "j"), 199.9D, set ? 200.1D : 230D);
    }

    // The merged cell's word is wider than its columns. What a column with a largest or a set width cannot take goes to the other one.
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void SaveAsPdf_AutomaticMergedCellGrowsTheColumnThatTheCallerLeavesOpen(bool set) {
        var widths = new List<OfficeLength?> { OfficeLength.Points(60D) };
        using PdfPigDocument pdf = RenderTextFlow(FitTable(0, new[] { 1000, 1000, 1000 }, "<w:tr>" + FitCell("i", "") + FitCell("j", "") + FitCell("k", "") + "</w:tr><w:tr>" +
            FitCell("m" + new string('w', 20), "<w:gridSpan w:val=\"2\"/>") + FitCell("n", "") + "</w:tr>"), "",
            tableStyle: new OfficeIMO.Pdf.PdfTableStyle { AutoFitColumns = true, ColumnWidths = set ? widths : null, ColumnMaxWidths = set ? null : widths });
        double word = FitWord(pdf, "m", 21) + FitCellMargins;
        Assert.Equal(60D, FitColumn(pdf, "i", "j"), .1D);
        Assert.InRange(FitColumn(pdf, "i", "k") - word, -.2D, .2D);
    }

    // The weights stand for the widths of the document's cells, also those of merged ones.
    [Theory]
    [InlineData("", "")]
    [InlineData("<w:tcW w:w=\"4000\" w:type=\"dxa\"/>", "")]
    [InlineData("<w:tcW w:w=\"2500\" w:type=\"pct\"/>", "")]
    [InlineData("<w:tcW w:w=\"4000\" w:type=\"dxa\"/>", "<w:tcW w:w=\"8000\" w:type=\"dxa\"/>")]
    [InlineData("", "<w:tcW w:w=\"5000\" w:type=\"pct\"/>")]
    public void SaveAsPdf_AutomaticColumnsShareTheTableByTheWeightsOfTheCallersTableStyle(string width, string mergedWidth) {
        string merged = mergedWidth.Length == 0 ? "" : "<w:tr>" + FitCell("k", mergedWidth + "<w:gridSpan w:val=\"2\"/>") + "</w:tr>";
        using PdfPigDocument pdf = RenderTextFlow(FitTable(8000, new[] { 4000, 4000 }, "<w:tr>" + FitCell("i", width) + FitCell("j", width) + "</w:tr>" + merged), "",
            tableStyle: new OfficeIMO.Pdf.PdfTableStyle { AutoFitColumns = true, ColumnWidthWeights = new List<double> { 3D, 1D } });
        Assert.InRange(FitColumn(pdf, "i", "j"), 290D, 310D);
    }

    // The last column in reading order takes what a merged cell asks for beyond the columns before it, whichever side it is on.
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_AutomaticMergedCellWidensTheLastColumnInReadingOrder(bool rightToLeft) {
        static string Width(int width) => "<w:tcW w:w=\"" + width + "\" w:type=\"dxa\"/>";
        string table = FitTable(0, new[] { 3000, 3000 }, "<w:tr>" + FitCell("i", Width(2000)) + FitCell("j", Width(1000)) + "</w:tr><w:tr>" +
            FitCell("m", Width(6000) + "<w:gridSpan w:val=\"2\"/>") + "</w:tr>");
        using PdfPigDocument pdf = RenderTextFlow(rightToLeft ? table.Replace("<w:tblPr>", "<w:tblPr><w:bidiVisual/>") : table, "");
        Assert.Equal(rightToLeft ? 200D : 100D, rightToLeft ? FitColumn(pdf, "j", "i") : FitColumn(pdf, "i", "j"), 1D);
    }

    // An empty list of weights sets none, also for a table that starts at the right.
    [Fact]
    public void SaveAsPdf_RightToLeftAutomaticTableIgnoresAnEmptyListOfWeights() {
        double Distance(List<double>? weights) {
            using PdfPigDocument pdf = RenderTextFlow(FitTable(0, new[] { 1000, 5000 }, "<w:tr>" + FitCell("i", "<w:tcW w:w=\"1000\" w:type=\"dxa\"/>") +
                FitCell("j", "<w:tcW w:w=\"5000\" w:type=\"dxa\"/>") + "</w:tr>").Replace("<w:tblPr>", "<w:tblPr><w:bidiVisual/>"), "",
                tableStyle: new OfficeIMO.Pdf.PdfTableStyle { AutoFitColumns = true, ColumnWidthWeights = weights });
            return FitColumn(pdf, "j", "i");
        }
        Assert.Equal(250D, Distance(null), 1D);
        Assert.Equal(250D, Distance(new List<double>()), 1D);
    }

    // A merged cell over the last two columns asks for more than they have. The three still share the table evenly.
    [Fact]
    public void SaveAsPdf_AutomaticMergedCellKeepsTheWeightsOfTheCallersTableStyle() {
        string Width(int width) => "<w:tcW w:w=\"" + width + "\" w:type=\"dxa\"/>";
        using PdfPigDocument pdf = RenderTextFlow(FitTable(9000, new[] { 1000, 2000, 6000 }, "<w:tr>" + FitCell("i", Width(1000)) + FitCell("j", Width(2000)) + FitCell("k", Width(6000)) + "</w:tr><w:tr>" +
            FitCell("m", Width(1000)) + FitCell("n", Width(8000) + "<w:gridSpan w:val=\"2\"/>") + "</w:tr>"), "",
            tableStyle: new OfficeIMO.Pdf.PdfTableStyle { AutoFitColumns = true, ColumnWidthWeights = new List<double> { 1D, 1D, 1D } });
        Assert.Equal(150D, FitColumn(pdf, "i", "j"), 1D);
        Assert.Equal(150D, FitColumn(pdf, "j", "k"), 1D);
    }

    // The cell margins of 10.8 points don't fit in a column that narrow, so they give way.
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void SaveAsPdf_AutomaticColumnKeepsAWidthOfTheCallerBelowItsCellMargins(bool set) {
        var widths = new List<OfficeLength?> { OfficeLength.Points(8D) };
        using PdfPigDocument pdf = RenderTextFlow(FitTable(8000, new[] { 4000, 4000 }, "<w:tr>" + FitCell("i", "") + FitCell("j", "") + "</w:tr>"), "",
            tableStyle: new OfficeIMO.Pdf.PdfTableStyle { AutoFitColumns = true, ColumnWidths = set ? widths : null, ColumnMaxWidths = set ? null : widths });
        // The second column has its left margin of 5.4 points, the first has none.
        Assert.Equal(8D + 5.4D, FitColumn(pdf, "i", "j"), .1D);
    }

    // Each column alone has cell margins of 10.8 points; together they are wider than the caller lets the table be.
    [Fact]
    public void SaveAsPdf_AutomaticTableKeepsTheWidthLimitOfTheCallerBelowItsCellMargins() {
        using PdfPigDocument pdf = RenderTextFlow(FitTable(8000, new[] { 4000, 4000 }, "<w:tr>" + FitCell("i", "") + FitCell("j", "") + "</w:tr>"), "",
            tableStyle: new OfficeIMO.Pdf.PdfTableStyle { AutoFitColumns = true, MaxWidth = OfficeLength.Points(10D) });
        Assert.Equal(5D, FitColumn(pdf, "i", "j"), .1D);
    }

    // The caller's style is the default for tables without a style of their own.
    [Fact]
    public void SaveAsPdf_AutomaticTableWithAStyleOfTheDocumentTakesNoWidthsFromTheCallersTableStyle() {
        using PdfPigDocument pdf = RenderTextFlow(FitTable(8000, new[] { 4000, 4000 }, "<w:tr>" + FitCell("i", "") + FitCell("i", "").Replace(">i<", ">j<") + "</w:tr>")
            .Replace("<w:tblPr>", "<w:tblPr><w:tblStyle w:val=\"Own\"/>"), "<w:style w:type=\"table\" w:styleId=\"Own\"><w:name w:val=\"Own\"/></w:style>",
            tableStyle: new OfficeIMO.Pdf.PdfTableStyle { AutoFitColumns = true, ColumnWidths = new List<OfficeLength?> { OfficeLength.Points(60D) } });
        Assert.Equal(200D, FitColumn(pdf, "i", "j"), 2D);
    }

    // An authored width of 50 points grows until the longest words fit, up to the caller's limit.
    [Theory]
    [InlineData(400D, true)]
    [InlineData(100D, false)]
    public void SaveAsPdf_AutomaticTableGrowsToItsWordsWithinTheWidthLimitOfTheCaller(double limit, bool fits) {
        using PdfPigDocument pdf = RenderTextFlow(FitTable(1000, new[] { 500, 500 }, "<w:tr>" + FitCell("iwwwwwwwwww", "") + FitCell("jwwwwwwwwww", "") + "</w:tr>"), "",
            tableStyle: new OfficeIMO.Pdf.PdfTableStyle { AutoFitColumns = true, MaxWidth = OfficeLength.Points(limit) });
        double word = FitWord(pdf, "i", 11) + FitCellMargins;
        Assert.InRange(FitColumn(pdf, "i", "j") - (fits ? word : limit / 2D), -2D, 2D);
    }

    // Neither word fits on the page, the second being about twice as long. The words shrink alike; the cell margins stay.
    [Fact]
    public void SaveAsPdf_AutomaticColumnsThatCannotHoldTheirWordsShrinkWithoutTheirMargins() {
        using PdfPigDocument pdf = RenderTextFlow(FitTable(0, new[] { 4000, 4000 }, "<w:tr>" +
            FitCell("i" + new string('w', 200), "") + FitCell("j" + new string('w', 400), "") + "</w:tr>"), "");
        var letters = pdf.GetPage(1).Letters;
        double Width(string letter) => letters.First(candidate => candidate.Value == letter).Width;
        double first = Width("i") + 200D * Width("w"), second = Width("j") + 400D * Width("w");
        double expected = FitCellMargins + first * (FitTextWidth - 2D * FitCellMargins) / (first + second);
        Assert.InRange(FitColumn(pdf, "i", "j") - expected, -.3D, .3D);
    }

    // The table asks for 25 points, so its first column shrinks to its longest word. The word beside a list number starts
    // after the number, and a later word at the left indent. Older layouts let every word hang, ignore a positive
    // first-line indent and make the tab after the number as wide as the left indent.
    [Theory]
    [InlineData(15, "<w:ind w:left=\"360\" w:firstLine=\"360\"/>", "i ", 18D)]
    [InlineData(14, "<w:ind w:left=\"360\" w:firstLine=\"360\"/>", "", 18D)]
    [InlineData(15, "<w:ind w:left=\"720\" w:hanging=\"360\"/>", "i ", 36D)]
    [InlineData(15, "<w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr>", "", 36D)]
    [InlineData(14, "<w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr>", "", 54D)]
    public void SaveAsPdf_AutomaticColumnHoldsItsLongestWordAtTheIndentWordGivesIt(int layout, string indent, string before, double expected) {
        using PdfPigDocument pdf = RenderTextFlow(FitTable(500, new[] { 4000, 4000 }, "<w:tr>" + FitCell("k", "") + FitCell("x", "") + "</w:tr><w:tr><w:tc><w:tcPr/><w:p><w:pPr>" + indent + "</w:pPr><w:r><w:t>" + before + "wwwwwwww</w:t></w:r></w:p></w:tc>" +
            FitCell("y", "") + "</w:tr>"), "", compatibilityMode: layout);
        double word = FitWord(pdf, "w", 8) + FitCellMargins;
        Assert.InRange(FitColumn(pdf, "k", "x") - word - expected, -.2D, .2D);
    }

    // The merged cell needs 300 points. The columns below it share them by the sum of their longest word and whole text.
    [Fact]
    public void SaveAsPdf_AutomaticMergedCellWidensItsColumnsByTheirContent() {
        using PdfPigDocument pdf = RenderTextFlow(FitTable(500, new[] { 3000, 3000 }, "<w:tr>" + FitCell("i", "") + FitCell("j w w w w w", "") + "</w:tr><w:tr>" +
            FitCell("wide", "<w:tcW w:w=\"6000\" w:type=\"dxa\"/><w:gridSpan w:val=\"2\"/><w:noWrap/>") + "</w:tr>"), "");
        var letters = pdf.GetPage(1).Letters;
        double i = letters.First(letter => letter.Value == "i").Width + FitCellMargins;
        double w = letters.First(letter => letter.Value == "w").Width + FitCellMargins;
        var second = letters.Where(letter => letter.Value is "j" or "w").Take(6).ToArray();
        double line = second[5].EndBaseLine.X - second[0].StartBaseLine.X + FitCellMargins;
        Assert.InRange(FitColumn(pdf, "i", "j") - 300D * 2D * i / (2D * i + w + line), -.3D, .3D);
    }

    // Each row is 30 points high, whichever of its edges has a rule. The table adds the last rule once at its end.
    [Theory]
    [InlineData("", 0D)]
    [InlineData("<w:top w:val=\"single\" w:sz=\"24\"/>", 0D)]
    [InlineData("<w:bottom w:val=\"single\" w:sz=\"24\"/>", 3D)]
    public void SaveAsPdf_ExactRowsKeepTheirHeightBesideThickRules(string borders, double added) {
        string row = "<w:tr><w:trPr><w:trHeight w:val=\"600\" w:hRule=\"exact\"/></w:trPr>" +
            GeometryCell(3000, "<w:tcBorders>" + borders + "</w:tcBorders>", GeometryLine("Row")) + "</w:tr>";
        using PdfPigDocument pdf = RenderTextFlow(GeometryLine("Before") +
            GeometryTable("", new[] { 3000 }, row + row + row).Replace("<w:p/>", GeometryLine("After")), "");
        Assert.Equal(20D + 90D + added, TextFlowWord(pdf, "Before").Y - TextFlowWord(pdf, "After").Y, 1);
    }

    // Only the second cell has rules, and the text of the whole row starts below them.
    [Fact]
    public void SaveAsPdf_TextOfARowStartsBelowTheThickestRuleOfAnyOfItsCells() {
        double Start(string borders) {
            using PdfPigDocument pdf = RenderTextFlow(GeometryLine("Before") + GeometryTable("", new[] { 3000, 3000 }, "<w:tr>" +
                GeometryCell(3000, "", GeometryLine("Plain")) + GeometryCell(3000, borders, GeometryLine("Ruled")) + "</w:tr>"), "");
            Assert.Equal(TextFlowWord(pdf, "Plain").Y, TextFlowWord(pdf, "Ruled").Y, 1);
            return TextFlowWord(pdf, "Before").Y - TextFlowWord(pdf, "Plain").Y;
        }
        Assert.Equal(6D, Start("<w:tcBorders><w:top w:val=\"single\" w:sz=\"48\"/></w:tcBorders>") - Start(""), 1);
    }

    // The second row has the table's rule of 3 points, although the cell above it asks for a thinner one or for none.
    // A rule of its own replaces that one, in whole twips: 32 for 13 eighths of a point.
    [Theory]
    [InlineData("<w:bottom w:val=\"single\" w:sz=\"4\"/>", "", 3D)]
    [InlineData("<w:bottom w:val=\"nil\"/>", "", 3D)]
    [InlineData("", "<w:top w:val=\"single\" w:sz=\"4\"/>", .5D)]
    [InlineData("", "<w:top w:val=\"nil\"/>", 0D)]
    [InlineData("", "<w:top w:val=\"single\" w:sz=\"13\"/>", 1.6D)]
    public void SaveAsPdf_RowKeepsRoomForItsOwnRuleWhateverTheCellAboveAsksFor(string above, string own, double rule) {
        static string Borders(string borders) => (borders.Length == 0 ? "" : "<w:tcBorders>" + borders + "</w:tcBorders>") +
            "<w:tcMar><w:top w:w=\"100\" w:type=\"dxa\"/><w:bottom w:w=\"100\" w:type=\"dxa\"/></w:tcMar>";
        using PdfPigDocument pdf = RenderTextFlow(GeometryTable("<w:tblBorders><w:insideH w:val=\"single\" w:sz=\"24\"/></w:tblBorders>", new[] { 3000 },
            "<w:tr>" + GeometryCell(3000, Borders(above), GeometryLine("Upper")) + "</w:tr><w:tr>" + GeometryCell(3000, Borders(own), GeometryLine("Lower")) + "</w:tr>"), "");
        Assert.Equal(30D + rule, TextFlowWord(pdf, "Upper").Y - TextFlowWord(pdf, "Lower").Y, 1);
    }

    // Raised text makes its line taller above the baseline and lowered text below it. A superscript alone changes nothing.
    [Theory]
    [InlineData("<w:position w:val=\"12\"/>", 6D, 0D)]
    [InlineData("<w:position w:val=\"-12\"/>", 0D, 6D)]
    [InlineData("<w:position w:val=\"12\"/><w:vertAlign w:val=\"superscript\"/>", 6D, 0D)]
    [InlineData("<w:vertAlign w:val=\"superscript\"/>", 0D, 0D)]
    public void SaveAsPdf_RaisedAndLoweredTextMakesItsLineTaller(string properties, double above, double below) {
        (double Above, double Below) Pitch(string run) {
            static string Line(string text) => "<w:p><w:pPr><w:spacing w:after=\"0\" w:line=\"480\" w:lineRule=\"auto\"/></w:pPr>" + text + "</w:p>";
            using PdfPigDocument pdf = RenderTextFlow(Line("<w:r><w:t>First</w:t></w:r>") +
                Line("<w:r><w:t xml:space=\"preserve\">Second </w:t></w:r><w:r><w:rPr>" + run + "</w:rPr><w:t>x</w:t></w:r>") + Line("<w:r><w:t>Third</w:t></w:r>"), "");
            double second = TextFlowWord(pdf, "Second").Y;
            return (TextFlowWord(pdf, "First").Y - second, second - TextFlowWord(pdf, "Third").Y);
        }
        var plain = Pitch("");
        var moved = Pitch(properties);
        Assert.InRange(moved.Above - plain.Above - above, -.15D, .15D);
        Assert.InRange(moved.Below - plain.Below - below, -.15D, .15D);
    }

    // The room left holds two lines of 20 points, a whole gap of 20 above them and half a gap below. That is enough for a
    // row with another row after it, while the last row keeps the whole gap below all of its parts.
    [Theory]
    [InlineData(false, 2)]
    [InlineData(true, 0)]
    public void SaveAsPdf_SpacedTableContinuesBelowHalfItsGapAndItsLastRowBelowAllOfIt(bool last, int kept) {
        string filler = "<w:p><w:pPr><w:spacing w:after=\"0\" w:line=\"12460\" w:lineRule=\"exact\"/></w:pPr><w:r><w:t>Fill</w:t></w:r></w:p>";
        string text = "<w:p><w:pPr><w:widowControl/><w:spacing w:after=\"0\" w:line=\"400\" w:lineRule=\"exact\"/></w:pPr><w:r>" +
            string.Join("<w:br/>", Enumerable.Range(1, 4).Select(line => "<w:t>L" + line + "</w:t>")) + "</w:r></w:p>";
        string next = last ? "" : "<w:tr>" + GeometryCell(4000, "", GeometryLine("Next")) + "</w:tr>";
        using PdfPigDocument pdf = RenderTextFlow(filler + GeometryTable("<w:tblCellSpacing w:w=\"200\" w:type=\"dxa\"/>", new[] { 4000 },
            "<w:tr>" + GeometryCell(4000, "", text) + "</w:tr>" + next), "");
        Assert.Equal(kept, pdf.GetPage(1).GetWords().Count(word => word.Text.StartsWith("L")));
        // On the second page the text starts below a whole gap, also in the rest of the first row.
        double top = pdf.GetPage(1).Height - 72D - pdf.GetPage(2).Letters[0].StartBaseLine.Y;
        Assert.InRange(top, 34D, 39D);
    }

    // Before Word 2013 layout, the text of a spaced table starts at the page margin, and its border, gap and cell margin hang outside.
    [Fact]
    public void SaveAsPdf_SpacedTableOfAnOlderLayoutHangsWithTheIndentOfTheNormalTable() {
        using PdfPigDocument pdf = RenderTextFlow(GeometryLine("Margin") + GeometryTable("<w:tblCellSpacing w:w=\"100\" w:type=\"dxa\"/>", new[] { 4000 },
            "<w:tr>" + GeometryCell(4000, "", GeometryLine("Cell")) + "</w:tr>"),
            "<w:style w:type=\"table\" w:default=\"1\" w:styleId=\"TableNormal\"><w:name w:val=\"Normal Table\"/><w:tblPr><w:tblInd w:w=\"0\" w:type=\"dxa\"/>" +
            "<w:tblCellMar><w:left w:w=\"108\" w:type=\"dxa\"/><w:right w:w=\"108\" w:type=\"dxa\"/></w:tblCellMar></w:tblPr></w:style>", compatibilityMode: 14);
        Assert.Equal(TextFlowWord(pdf, "Margin").X, TextFlowWord(pdf, "Cell").X, 1);
    }

    // A floating table keeps its distance from the margin in a section with several columns, where it stays in the flow.
    [Theory]
    [InlineData("<w:tblCellSpacing w:w=\"100\" w:type=\"dxa\"/>", 1)]
    [InlineData("<w:tblCellSpacing w:w=\"100\" w:type=\"dxa\"/>", 2)]
    [InlineData("", 1)]
    [InlineData("", 2)]
    public void SaveAsPdf_FloatingTableOfAnOlderLayoutPlacesItsTextAtItsCoordinate(string spacing, int columns) {
        const string borders = "<w:tblBorders><w:top w:val=\"single\" w:sz=\"8\"/><w:left w:val=\"single\" w:sz=\"8\"/><w:bottom w:val=\"single\" w:sz=\"8\"/><w:right w:val=\"single\" w:sz=\"8\"/></w:tblBorders>";
        using PdfPigDocument pdf = RenderTextFlow(GeometryLine("Margin") + GeometryTable("<w:tblpPr w:horzAnchor=\"text\" w:vertAnchor=\"text\" w:tblpX=\"1000\" w:tblpY=\"1\"/>" + spacing + borders, new[] { 2000 },
            "<w:tr>" + GeometryCell(2000, "", GeometryLine("Cell")) + "</w:tr>") + GeometryLine("After") +
            (columns == 1 ? "" : "<w:p><w:pPr><w:sectPr><w:type w:val=\"continuous\"/><w:pgSz w:w=\"11906\" w:h=\"16838\"/><w:pgMar w:top=\"1440\" w:right=\"1440\" w:bottom=\"1440\" w:left=\"1440\" w:header=\"708\" w:footer=\"708\" w:gutter=\"0\"/><w:cols w:num=\"2\" w:space=\"720\"/></w:sectPr></w:pPr></w:p>"),
            "<w:style w:type=\"table\" w:default=\"1\" w:styleId=\"TableNormal\"><w:name w:val=\"Normal Table\"/><w:tblPr><w:tblInd w:w=\"0\" w:type=\"dxa\"/>" +
            "<w:tblCellMar><w:left w:w=\"108\" w:type=\"dxa\"/><w:right w:w=\"108\" w:type=\"dxa\"/></w:tblCellMar></w:tblPr></w:style>", compatibilityMode: 14);
        Assert.InRange(TextFlowWord(pdf, "Cell").X - TextFlowWord(pdf, "Margin").X, 49.4D, 50.6D);
    }

    // The second row leaves out the first column. The width it names for that column counts beside the one that another row
    // gives it, but not where the other row leaves the column to its content.
    [Theory]
    [InlineData("<w:wBefore w:w=\"3000\" w:type=\"dxa\"/>", "<w:tcW w:w=\"1000\" w:type=\"dxa\"/>", 150D)]
    [InlineData("<w:wBefore w:w=\"600\" w:type=\"dxa\"/>", "<w:tcW w:w=\"1000\" w:type=\"dxa\"/>", 50D)]
    [InlineData("<w:wBefore w:w=\"3000\" w:type=\"dxa\"/>", "<w:tcW w:w=\"5000\" w:type=\"dxa\"/><w:gridSpan w:val=\"2\"/>", 150D)]
    [InlineData("", "<w:tcW w:w=\"5000\" w:type=\"dxa\"/><w:gridSpan w:val=\"2\"/>", 0D)]
    [InlineData("<w:wBefore w:w=\"3000\" w:type=\"dxa\"/>", "", null)]
    public void SaveAsPdf_AutomaticColumnThatARowLeavesOutTakesTheWidthOfTheRow(string before, string first, double? expected) {
        const string width = "<w:tcW w:w=\"2000\" w:type=\"dxa\"/>";
        using PdfPigDocument pdf = RenderTextFlow(FitTable(0, new[] { 1000, 2000 }, "<w:tr>" + FitCell("i", first) + (first.Contains("gridSpan") ? "" : FitCell("k", width)) +
            "</w:tr><w:tr><w:trPr><w:gridBefore w:val=\"1\"/>" + before + "</w:trPr>" + FitCell("j", width) + "</w:tr>"), "");
        double content = pdf.GetPage(1).Letters.First(letter => letter.Value == "i").Width + FitCellMargins;
        Assert.InRange(FitColumn(pdf, "i", "j") - (expected ?? content), -.4D, .4D);
    }

    // The inner table has a gap of 10 points around each of its two cells, which the outer column has to hold too.
    [Fact]
    public void SaveAsPdf_AutomaticColumnHoldsANestedTableWithCellSpacing() {
        string inner = FitTable(0, new[] { 100, 100 }, "<w:tr>" + FitCell("wwwwwwww", "") + FitCell("k", "") + "</w:tr>")
            .Replace("<w:tblCellMar>", "<w:tblCellSpacing w:w=\"100\" w:type=\"dxa\"/><w:tblCellMar>");
        using PdfPigDocument pdf = RenderTextFlow(FitTable(0, new[] { 4000, 100 }, "<w:tr>" + FitCell(Words(200), "") +
            "<w:tc><w:tcPr/>" + inner + "</w:tc></w:tr>"), "");
        Assert.Contains(pdf.GetPage(1).GetWords(), word => word.Text == "wwwwwwww");
        var k = pdf.GetPage(1).Letters.First(letter => letter.Value == "k");
        // The last cell margin, the gap and the margin of the outer cell lie between the text and the end of the line.
        Assert.InRange(72D + FitTextWidth - k.EndBaseLine.X - 5.4D - 10D - 5.4D, -.5D, .5D);
    }

    // A tracked change of the grid keeps the stored widths of a table in the text, but not those of a table in a cell.
    [Fact]
    public void SaveAsPdf_NestedAutomaticTableFitsItsCellsDespiteATrackedGridChange() {
        const string width = "<w:tcW w:w=\"1000\" w:type=\"dxa\"/>";
        string inner = FitTable(0, new[] { 3000, 1000 }, "<w:tr>" + FitCell("i", width) + FitCell("j", width) + "</w:tr>",
            "<w:tblGridChange w:id=\"1\"><w:tblGrid><w:gridCol w:w=\"2000\"/><w:gridCol w:w=\"2000\"/></w:tblGrid></w:tblGridChange>");
        using PdfPigDocument pdf = RenderTextFlow(FitTable(0, new[] { 6000 }, "<w:tr><w:tc><w:tcPr><w:tcW w:w=\"6000\" w:type=\"dxa\"/></w:tcPr>" +
            inner + "</w:tc></w:tr>"), "");
        Assert.InRange(FitColumn(pdf, "i", "j"), 49.6D, 50.4D);
    }

    // The rule belongs to the first cell, although the cell below claims to continue a merged one.
    [Fact]
    public void SaveAsPdf_RuleOfACellStaysAboveAMergedPartWithoutAStart() {
        static string Row(string first, string text) => "<w:tr>" + GeometryCell(3000, first, GeometryLine("")) + GeometryCell(3000, "", GeometryLine(text)) + "</w:tr>";
        using PdfPigDocument pdf = RenderTextFlow(GeometryTable("", new[] { 3000, 3000 },
            Row("<w:tcBorders><w:bottom w:val=\"single\" w:sz=\"24\"/></w:tcBorders>", "One") + Row("<w:vMerge/>", "Two") + Row("", "Three")), "");
        Assert.Equal(23D, TextFlowWord(pdf, "One").Y - TextFlowWord(pdf, "Two").Y, 1);
        Assert.Equal(20D, TextFlowWord(pdf, "Two").Y - TextFlowWord(pdf, "Three").Y, 1);
    }

    // Text lowered by more than its ascent needs no room above the baseline of its line.
    [Fact]
    public void SaveAsPdf_LineWithOnlyFarLoweredTextStartsAtItsBaseline() {
        static string Line(string text) => "<w:p><w:pPr><w:spacing w:after=\"0\" w:line=\"240\" w:lineRule=\"auto\"/></w:pPr>" + text + "</w:p>";
        double Below(string properties) {
            using PdfPigDocument pdf = RenderTextFlow(Line("<w:r><w:t>First</w:t></w:r>") + Line("<w:r>" + properties + "<w:t>x</w:t></w:r>"), "");
            return TextFlowWord(pdf, "First").Y - TextFlowWord(pdf, "x").Y;
        }
        // Only the descent of the line above is left between it and the baseline that the text hangs 40 points below.
        double plain = Below(""), lowered = Below("<w:rPr><w:position w:val=\"-80\"/></w:rPr>") - 40D;
        Assert.InRange(lowered, 0D, plain / 2D);
    }

    private static string Words(int count) => string.Join(" ", Enumerable.Repeat("w", count));

    // The width of a word that repeats its second letter to the end, with the kerning between its letters.
    private static double FitWord(PdfPigDocument pdf, string first, int length) {
        var letters = pdf.GetPage(1).Letters.SkipWhile(letter => letter.Value != first).Take(3).ToArray();
        double Advance(int letter) => letters[letter + 1].StartBaseLine.X - letters[letter].StartBaseLine.X;
        return Advance(0) + (length - 2) * Advance(1) + letters[2].Width;
    }

    private static double FitColumn(PdfPigDocument pdf, string first, string second) {
        var letters = pdf.GetPage(1).Letters;
        double Start(string text) => letters.First(letter => letter.Value == text).StartBaseLine.X;
        return Start(second) - Start(first);
    }

    // A width of 0 is an automatic one.
    private static string FitTable(int width, int[] grid, string rows, string gridChange = "") =>
        "<w:tbl><w:tblPr><w:tblW w:w=\"" + width + "\" w:type=\"" + (width == 0 ? "auto" : "dxa") + "\"/><w:tblCellMar><w:left w:w=\"108\" w:type=\"dxa\"/>" +
        "<w:right w:w=\"108\" w:type=\"dxa\"/></w:tblCellMar></w:tblPr><w:tblGrid>" +
        string.Concat(grid.Select(column => "<w:gridCol w:w=\"" + column + "\"/>")) + gridChange + "</w:tblGrid>" + rows + "</w:tbl><w:p/>";

    private static string FitCell(string text, string properties) =>
        "<w:tc><w:tcPr>" + properties + "</w:tcPr>" + GeometryLine(text) + "</w:tc>";
}
