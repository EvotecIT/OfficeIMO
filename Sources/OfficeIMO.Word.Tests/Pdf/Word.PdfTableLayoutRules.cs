using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using W = DocumentFormat.OpenXml.Wordprocessing;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    private const string TableRuleNamespace = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";
    private const string TableRuleBorders = "<w:tblBorders><w:top w:val=\"single\" w:sz=\"8\"/><w:left w:val=\"single\" w:sz=\"8\"/><w:bottom w:val=\"single\" w:sz=\"8\"/>" +
        "<w:right w:val=\"single\" w:sz=\"8\"/><w:insideH w:val=\"single\" w:sz=\"8\"/><w:insideV w:val=\"single\" w:sz=\"8\"/></w:tblBorders>";

    [Fact]
    public void SaveAsPdf_NestedTableConvertsInsideTextColumns() {
        using var document = WordDocument.Create();
        WordPartXml.EditSectionProperties(document.Sections[0], section => {
            section.RemoveAllChildren<W.Columns>();
            section.AddChild(new W.Columns { ColumnCount = 2, Space = "400" });
        });
        string nested = TableRuleTable("", new[] { 1200, 1200 }, TableRuleRow("",
            TableRuleCell(1200, TableRuleParagraph("INONE")), TableRuleCell(1200, TableRuleParagraph("INTWO"))));
        using var pdf = OpenTableRulePdf(document, TableRuleTable("", new[] { 2800 }, TableRuleRow("", TableRuleCell(2800, nested + TableRuleParagraph("AFTER")))));

        Assert.Equal(60D, TableRuleX(pdf, "INTWO") - TableRuleX(pdf, "INONE"), 1);
        Assert.Equal(TableRuleY(pdf, "INONE"), TableRuleY(pdf, "INTWO"), 2);
        Assert.Equal(12D, TableRuleY(pdf, "INONE") - TableRuleY(pdf, "AFTER"), 1);
    }

    [Fact]
    public void SaveAsPdf_TableShowsMergeContinuationWithoutAMergedCellAbove() {
        using var pdf = OpenTableRulePdf(TableRuleTable("", new[] { 2000, 2000 },
            TableRuleRow("", TableRuleCell(2000, TableRuleParagraph("FIRST"), "<w:vMerge/>"), TableRuleCell(2000, TableRuleParagraph("SECOND")))));

        Assert.Equal(TableRuleY(pdf, "SECOND"), TableRuleY(pdf, "FIRST"), 2);
    }

    [Theory]
    [InlineData("<w:tcBorders><w:bottom w:val=\"single\" w:sz=\"48\"/></w:tcBorders>", "", 5D)]
    [InlineData("", "<w:tcBorders><w:top w:val=\"single\" w:sz=\"48\"/></w:tcBorders>", 5D)]
    [InlineData("", "<w:tcMar><w:top w:w=\"200\" w:type=\"dxa\"/></w:tcMar>", 10D)]
    public void SaveAsPdf_TableRowsLeaveRoomForBordersAndMarginsInsideMergedCells(string first, string second, double growth) {
        double Advance(string start, string continuation) {
            using var pdf = OpenTableRulePdf(TableRuleTable(TableRuleBorders, new[] { 2000, 2000 },
                TableRuleRow("", TableRuleCell(2000, TableRuleParagraph("MERGED"), "<w:vMerge w:val=\"restart\"/>" + start), TableRuleCell(2000, TableRuleParagraph("UPPER"))),
                TableRuleRow("", TableRuleCell(2000, TableRuleParagraph(""), "<w:vMerge/>" + continuation), TableRuleCell(2000, TableRuleParagraph("LOWER")))));
            return TableRuleY(pdf, "UPPER") - TableRuleY(pdf, "LOWER");
        }

        Assert.Equal(growth, Advance(first, second) - Advance("", ""), 1);
    }

    [Fact]
    public void SaveAsPdf_TableStyleWithoutBandSizeDrawsNoBands() {
        using var document = WordDocument.Create();
        WordPartXml.EditStyles(document, styles => styles.Append(new W.Style("<w:style " + TableRuleNamespace +
            " w:type=\"table\" w:customStyle=\"1\" w:styleId=\"Banded\"><w:name w:val=\"Banded\"/><w:tblStylePr w:type=\"band1Horz\"><w:pPr><w:jc w:val=\"right\"/></w:pPr></w:tblStylePr></w:style>")));
        using var pdf = OpenTableRulePdf(document, TableRuleTable("<w:tblStyle w:val=\"Banded\"/>", new[] { 4000 },
            TableRuleRow("", TableRuleCell(4000, TableRuleParagraph("ONE"))), TableRuleRow("", TableRuleCell(4000, TableRuleParagraph("TWO")))));

        Assert.Equal(TableRuleX(pdf, "TWO"), TableRuleX(pdf, "ONE"), 1);
    }

    [Fact]
    public void SaveAsPdf_TableStyleRowAlignmentPlacesTheTable() {
        using var document = WordDocument.Create();
        WordPartXml.EditStyles(document, styles => styles.Append(new W.Style("<w:style " + TableRuleNamespace +
            " w:type=\"table\" w:customStyle=\"1\" w:styleId=\"Centred\"><w:name w:val=\"Centred\"/><w:trPr><w:jc w:val=\"center\"/></w:trPr></w:style>")));
        using var pdf = OpenTableRulePdf(document, TableRuleTable("<w:tblStyle w:val=\"Centred\"/>", new[] { 2000 },
            TableRuleRow("", TableRuleCell(2000, TableRuleParagraph("CENTRED")))));

        // A 100 pt table in the middle of a 320 pt text area starts 110 pt after the margin.
        Assert.InRange(TableRuleX(pdf, "CENTRED"), 40D + 109D, 40D + 117D);
    }

    [Fact]
    public void SaveAsPdf_TableWithMissingStyleStartsWhereAPlainTableDoes() {
        double Start(string style) {
            using var document = WordDocument.Create();
            WordPartXml.EditSettings(document, settings => {
                foreach (var setting in settings.Descendants<W.CompatibilitySetting>().Where(item => item.Name?.Value == W.CompatSettingNameValues.CompatibilityMode)) setting.Val = "14";
            });
            using var pdf = OpenTableRulePdf(document, TableRuleTable(style, new[] { 2000 }, TableRuleRow("", TableRuleCell(2000, TableRuleParagraph("CELL")))));
            return TableRuleX(pdf, "CELL");
        }

        Assert.Equal(Start(""), Start("<w:tblStyle w:val=\"NotThere\"/>"), 2);
    }

    [Theory]
    [InlineData("<w:trHeight w:val=\"12000\" w:hRule=\"atLeast\"/>", 1)]
    [InlineData("<w:trHeight w:val=\"12000\" w:hRule=\"exact\"/>", 1)]
    [InlineData("<w:cantSplit/>", 40)]
    [InlineData("<w:tblHeader/>", 40)]
    public void SaveAsPdf_TableRowTallerThanAPageStartsOnTheNextPage(string row, int lines) {
        string tall = string.Concat(Enumerable.Range(0, lines).Select(line => TableRuleParagraph("TALL" + line)));
        using var pdf = OpenTableRulePdf(TableRuleParagraph("BEFORE") +
            TableRuleTable("", new[] { 2000 }, TableRuleRow(row, TableRuleCell(2000, tall)), TableRuleRow("", TableRuleCell(2000, TableRuleParagraph("LAST")))));

        Assert.Equal(3, pdf.NumberOfPages);
        Assert.Equal("BEFORE", Assert.Single(pdf.GetPage(1).GetWords()).Text);
        Assert.Equal("TALL0", pdf.GetPage(2).GetWords().First().Text);
        Assert.Equal("LAST", pdf.GetPage(3).GetWords().Last().Text);
    }

    // The table sets a thick rule between its rows, which the rows can turn off for themselves.
    [Theory]
    [InlineData(false, 5.5D)]
    [InlineData(true, 0D)]
    public void SaveAsPdf_RowExceptionsTurnOffTheRuleInsideAMergedCell(bool exception, double growth) {
        string except = exception ? "<w:tblPrEx><w:tblBorders><w:insideH w:val=\"nil\"/></w:tblBorders></w:tblPrEx>" : "";
        double Advance(int size) {
            using var pdf = OpenTableRulePdf(TableRuleTable("<w:tblBorders><w:insideH w:val=\"single\" w:sz=\"" + size + "\"/></w:tblBorders>", new[] { 2000, 2000 },
                TableRuleRow("", TableRuleCell(2000, TableRuleParagraph("MERGED"), "<w:vMerge w:val=\"restart\"/>"), TableRuleCell(2000, TableRuleParagraph("UPPER"))).Replace("<w:tr>", "<w:tr>" + except),
                TableRuleRow("", TableRuleCell(2000, TableRuleParagraph(""), "<w:vMerge/>"), TableRuleCell(2000, TableRuleParagraph("LOWER"))).Replace("<w:tr>", "<w:tr>" + except)));
            return TableRuleY(pdf, "UPPER") - TableRuleY(pdf, "LOWER");
        }

        Assert.Equal(growth, Advance(48) - Advance(4), 1);
    }

    [Fact]
    public void SaveAsPdf_MergedCellTakesItsBottomBorderFromItsLastRow() {
        const string noBottom = "<w:tcBorders><w:bottom w:val=\"nil\"/></w:tcBorders>";
        const string thickBottom = "<w:tcBorders><w:bottom w:val=\"single\" w:sz=\"24\"/></w:tcBorders>";
        using var pdf = OpenTableRulePdf(TableRuleTable("", new[] { 2000, 2000 },
            TableRuleRow("", TableRuleCell(2000, TableRuleParagraph("MERGED"), "<w:vMerge w:val=\"restart\"/>" + noBottom), TableRuleCell(2000, TableRuleParagraph("UPPER"))),
            TableRuleRow("", TableRuleCell(2000, TableRuleParagraph(""), "<w:vMerge/>" + thickBottom), TableRuleCell(2000, TableRuleParagraph("LOWER")))));

        var border = Assert.Single(pdf.GetPage(1).Paths, path => path.IsStroked);
        Assert.Equal(3D, border.LineWidth, 2);
        Assert.True(border.GetBoundingRectangle()!.Value.Top < TableRuleY(pdf, "LOWER"));
    }

    // Word draws both rules down from the same line, so the thin one lies above the middle of the thick one.
    [Fact]
    public void SaveAsPdf_SideBorderReachesTheThinTopBorderBesideAThickOne() {
        static string Borders(int top) => $"<w:tcBorders><w:top w:val=\"single\" w:sz=\"{top}\"/><w:left w:val=\"single\" w:sz=\"8\"/></w:tcBorders>";
        using var pdf = OpenTableRulePdf(TableRuleTable("", new[] { 2000, 2000 }, TableRuleRow("",
            TableRuleCell(2000, TableRuleParagraph("THIN"), Borders(8)), TableRuleCell(2000, TableRuleParagraph("THICK"), Borders(48)))));
        var rules = pdf.GetPage(1).Paths.Where(path => path.IsStroked).Select(path => (Width: path.LineWidth, Box: path.GetBoundingRectangle()!.Value)).ToArray();
        var side = rules.Where(rule => rule.Box.Height > rule.Box.Width).OrderBy(rule => rule.Box.Left).First();
        var top = rules.Where(rule => rule.Box.Width > rule.Box.Height).OrderBy(rule => rule.Box.Left).First();
        Assert.True(side.Box.Top >= top.Box.Centroid.Y - top.Width / 2D - 0.05D, $"The side ends at {side.Box.Top}, the top border is at {top.Box.Centroid.Y}.");
    }

    [Fact]
    public void SaveAsPdf_NestedFixedTableWithCellSpacingKeepsTheOuterColumnWidth() {
        double Second(string spacing) {
            string nested = TableRuleTable("<w:tblW w:w=\"2400\" w:type=\"dxa\"/>" + spacing + "<w:tblLayout w:type=\"fixed\"/>", new[] { 1200, 1200 }, TableRuleRow("",
                TableRuleCell(1200, TableRuleParagraph("A")), TableRuleCell(1200, TableRuleParagraph("B"))));
            using var pdf = OpenTableRulePdf(TableRuleTable("", new[] { 2600, 2000 },
                TableRuleRow("", TableRuleCell(2600, nested), TableRuleCell(2000, TableRuleParagraph("SECOND")))));
            return TableRuleX(pdf, "SECOND");
        }

        Assert.Equal(Second(""), Second("<w:tblCellSpacing w:w=\"60\" w:type=\"dxa\"/>"), 1);
    }

    [Theory]
    [InlineData("<w:vMerge w:val=\"restart\"/>", "", "<w:vMerge/>")]
    [InlineData("", "<w:trHeight w:val=\"1000\" w:hRule=\"exact\"/>", "")]
    public void SaveAsPdf_NestedTableKeepsItsColumnsInMergedCellsAndExactRows(string first, string row, string second) {
        string nested = TableRuleTable("", new[] { 1200, 1200 }, TableRuleRow("",
            TableRuleCell(1200, TableRuleParagraph("INONE")), TableRuleCell(1200, TableRuleParagraph("INTWO"))));
        using var pdf = OpenTableRulePdf(TableRuleTable("", new[] { 2800, 2000 },
            TableRuleRow(row, TableRuleCell(2800, nested, first), TableRuleCell(2000, TableRuleParagraph("UPPER"))),
            TableRuleRow("", TableRuleCell(2800, TableRuleParagraph(""), second), TableRuleCell(2000, TableRuleParagraph("LOWER")))));

        Assert.Equal(60D, TableRuleX(pdf, "INTWO") - TableRuleX(pdf, "INONE"), 1);
        Assert.Equal(TableRuleY(pdf, "UPPER"), TableRuleY(pdf, "INTWO"), 1);
        Assert.Equal(row.Length == 0 ? 12D : 50D, TableRuleY(pdf, "UPPER") - TableRuleY(pdf, "LOWER"), 1);
    }

    // The cell beside the nested table and the cell that holds it both keep their floating shapes.
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void SaveAsPdf_FloatingShapeInARowWithANestedTableIsDrawn(bool besideNestedTable) {
        string shape = "<w:p><w:r>" + RunningGroupDrawing(10, 20, 80, 30, "<wp:wrapNone/>", RunningGroupBar, group: false).OuterXml
            .Replace("positionH relativeFrom=\"page\"", "positionH relativeFrom=\"column\"").Replace("positionV relativeFrom=\"page\"", "positionV relativeFrom=\"paragraph\"") + "</w:r><w:r><w:t>ANCHOR</w:t></w:r></w:p>";
        string nested = TableRuleTable("", new[] { 1200 }, TableRuleRow("", TableRuleCell(1200, TableRuleParagraph("INNER"))));
        using var pdf = OpenTableRulePdf(TableRuleTable("", new[] { 2800, 2000 }, TableRuleRow("",
            TableRuleCell(2800, besideNestedTable ? nested : shape + nested), TableRuleCell(2000, besideNestedTable ? shape : TableRuleParagraph("SECOND")))));

        var bar = Assert.Single(pdf.GetPage(1).Paths, path => path.IsFilled).GetBoundingRectangle()!.Value;
        Assert.Equal(80D, bar.Width, 1);
        Assert.Equal(30D, bar.Height, 1);
    }

    [Fact]
    public void SaveAsPdf_CellWithOnlyAHiddenTableTakesNoLine() {
        double Advance(string content) {
            using var pdf = OpenTableRulePdf(TableRuleTable("", new[] { 4000 }, TableRuleRow("", TableRuleCell(4000, TableRuleParagraph("ABOVE"))),
                TableRuleRow("", TableRuleCell(4000, content + TableRuleParagraph(""), content.Length == 0 ? "" : "<w:hideMark/>")), TableRuleRow("", TableRuleCell(4000, TableRuleParagraph("BELOW")))));
            return TableRuleY(pdf, "ABOVE") - TableRuleY(pdf, "BELOW");
        }

        string hidden = TableRuleTable("", new[] { 2000 }, TableRuleRow("<w:hidden/>", TableRuleCell(2000,
            "<w:p><w:pPr><w:rPr><w:vanish/></w:rPr></w:pPr><w:r><w:rPr><w:vanish/></w:rPr><w:t>HIDDEN</w:t></w:r></w:p>")));
        Assert.Equal(12D, Advance("") - Advance(hidden), 1);
    }

    private static string TableRuleParagraph(string text) =>
        "<w:p><w:pPr><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"240\" w:lineRule=\"exact\"/></w:pPr>" + (text.Length == 0 ? "" : "<w:r><w:t>" + text + "</w:t></w:r>") + "</w:p>";

    private static string TableRuleCell(int width, string content, string properties = "") =>
        "<w:tc><w:tcPr><w:tcW w:w=\"" + width + "\" w:type=\"dxa\"/>" + properties + "</w:tcPr>" + content + (content.EndsWith("</w:tbl>", StringComparison.Ordinal) ? "<w:p/>" : "") + "</w:tc>";

    private static string TableRuleRow(string properties, params string[] cells) => "<w:tr><w:trPr>" + properties + "</w:trPr>" + string.Concat(cells) + "</w:tr>";

    private static string TableRuleTable(string properties, int[] columns, params string[] rows) => "<w:tbl><w:tblPr>" + properties + "</w:tblPr><w:tblGrid>" +
        string.Concat(columns.Select(width => "<w:gridCol w:w=\"" + width + "\"/>")) + "</w:tblGrid>" + string.Concat(rows) + "</w:tbl>";

    private static PdfPigDocument OpenTableRulePdf(string content) {
        using var document = WordDocument.Create();
        return OpenTableRulePdf(document, content);
    }

    private static PdfPigDocument OpenTableRulePdf(WordDocument document, string content) {
        WordPartXml.EditBody(document, body => {
            foreach (var child in body.ChildElements.Where(child => child is not W.SectionProperties).ToArray()) child.Remove();
            var parsed = new W.Body("<w:body " + TableRuleNamespace + ">" + content + "</w:body>");
            int index = 0;
            foreach (var child in parsed.ChildElements.ToArray()) { child.Remove(); body.InsertAt(child, index++); }
        });
        return OpenVerticalGeometryPdf(document);
    }

    private static UglyToad.PdfPig.Content.Word TableRuleWord(PdfPigDocument pdf, string text) =>
        Assert.Single(pdf.GetPages().SelectMany(page => page.GetWords()), word => word.Text == text);

    private static double TableRuleX(PdfPigDocument pdf, string text) => TableRuleWord(pdf, text).Letters[0].StartBaseLine.X;

    private static double TableRuleY(PdfPigDocument pdf, string text) => TableRuleWord(pdf, text).Letters[0].StartBaseLine.Y;
}
