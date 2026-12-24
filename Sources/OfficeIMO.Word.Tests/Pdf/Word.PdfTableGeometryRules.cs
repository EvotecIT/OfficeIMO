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

    private static string GeometryTable(string properties, int[] columns, string rows) =>
        "<w:tbl><w:tblPr>" + properties + "<w:tblW w:w=\"" + columns.Sum() + "\" w:type=\"dxa\"/><w:tblLayout w:type=\"fixed\"/></w:tblPr><w:tblGrid>" +
        string.Concat(columns.Select(width => "<w:gridCol w:w=\"" + width + "\"/>")) + "</w:tblGrid>" + rows + "</w:tbl><w:p/>";

    private static string GeometryCell(int width, string properties, string content) =>
        "<w:tc><w:tcPr><w:tcW w:w=\"" + width + "\" w:type=\"dxa\"/>" + properties + "</w:tcPr>" + content + "</w:tc>";

    private static string GeometryLine(string text) =>
        "<w:p><w:pPr><w:spacing w:after=\"0\" w:line=\"400\" w:lineRule=\"exact\"/></w:pPr><w:r><w:t>" + text + "</w:t></w:r></w:p>";
}
