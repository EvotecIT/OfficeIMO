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
