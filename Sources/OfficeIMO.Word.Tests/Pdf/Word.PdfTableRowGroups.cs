using System.Linq;
using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using UglyToad.PdfPig.Content;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    // A frame on the first paragraph of a row takes that row out of the text to the frame's position. The rows around
    // it close up, and a frame in another cell has no effect.
    [Fact]
    public void SaveAsPdf_FramedTableRowFloatsAwayFromTheOtherRows() {
        const string frame = "<w:pPr><w:framePr w:wrap=\"around\" w:vAnchor=\"page\" w:hAnchor=\"page\" w:x=\"6000\" w:y=\"8000\"/></w:pPr>";
        Dictionary<char, (double X, double Y)> letters = TableRowGroupLetters("<w:tblW w:w=\"0\" w:type=\"auto\"/>",
            TableRowGroupRow("", TableRowGroupCell("", "A"), TableRowGroupCell(frame, "B")) +
            TableRowGroupRow("", TableRowGroupCell(frame, "C"), TableRowGroupCell("", "D")) +
            TableRowGroupRow("", TableRowGroupCell("", "E"), TableRowGroupCell("", "F")));

        double pitch = letters['E'].Y - letters['A'].Y;
        Assert.InRange(pitch, 8D, 30D);
        Assert.Equal(letters['A'].Y, letters['B'].Y, 1);
        Assert.InRange(letters['C'].Y, 400D, 415D);
        Assert.Equal(letters['C'].Y, letters['D'].Y, 1);
        Assert.InRange(letters['C'].X, 294D, 306D);
    }

    // When the tracked change turned a fixed table into an automatic one, its rows with and without a change of their
    // own are separate tables. Floating ones start at the same position; a merged cell starts again in each.
    [Theory]
    [InlineData("fixed", true)]
    [InlineData("autofit", false)]
    public void SaveAsPdf_RowsOfATableChangedFromFixedColumnsAreSeparateTables(string previousLayout, bool separate) {
        const string position = "<w:tblpPr w:leftFromText=\"180\" w:rightFromText=\"180\" w:vertAnchor=\"page\" w:horzAnchor=\"page\" w:tblpX=\"4000\" w:tblpY=\"6000\"/>";
        const string rowChange = "<w:trPr><w:trPrChange w:id=\"2\" w:author=\"A\"><w:trPr/></w:trPrChange></w:trPr>";
        Dictionary<char, (double X, double Y)> letters = TableRowGroupLetters(
            position + "<w:tblW w:w=\"0\" w:type=\"auto\"/><w:tblPrChange w:id=\"1\" w:author=\"A\"><w:tblPr>" + position +
            "<w:tblW w:w=\"0\" w:type=\"auto\"/><w:tblLayout w:type=\"" + previousLayout + "\"/></w:tblPr></w:tblPrChange>",
            TableRowGroupRow(rowChange, TableRowGroupCell("", "A", "<w:vMerge w:val=\"restart\"/>"), TableRowGroupCell("", "B")) +
            TableRowGroupRow("", TableRowGroupCell("", "C", "<w:vMerge/>"), TableRowGroupCell("", "D")) +
            TableRowGroupRow("", TableRowGroupCell("", "E"), TableRowGroupCell("", "F")));

        double pitch = letters['F'].Y - letters['D'].Y;
        Assert.InRange(pitch, 8D, 30D);
        Assert.Equal(separate ? 0D : pitch, letters['D'].Y - letters['B'].Y, 0.1D);
        Assert.Equal(separate, letters.ContainsKey('C'));
    }


    // A default style of the caller sets rows and cells of the whole table, also when the table becomes several.
    [Theory]
    [InlineData(1)]
    [InlineData(2)]
    public void SaveAsPdf_RowSettingsOfTheDefaultStyleFollowTheRowsOfSeparateTables(int changedRow) {
        const string rowChange = "<w:trPr><w:trPrChange w:id=\"2\" w:author=\"A\"><w:trPr/></w:trPrChange></w:trPr>";
        using WordDocument document = LoadReviewMarkupDocument(
            "<w:tbl><w:tblPr><w:tblW w:w=\"0\" w:type=\"auto\"/><w:tblPrChange w:id=\"1\" w:author=\"A\"><w:tblPr><w:tblW w:w=\"0\" w:type=\"auto\"/>" +
            "<w:tblLayout w:type=\"fixed\"/></w:tblPr></w:tblPrChange></w:tblPr><w:tblGrid><w:gridCol w:w=\"2000\"/><w:gridCol w:w=\"2000\"/></w:tblGrid>" +
            string.Concat("ABCD".Select((name, row) => TableRowGroupRow(row < changedRow ? rowChange : "", TableRowGroupCell("", name.ToString()), TableRowGroupCell("", "x")))) + "</w:tbl><w:p/>");
        using PdfDocument export = document.ToPdf(new WordPdfExportOptions {
            IncludePageNumbers = false,
            PdfOptions = new PdfCreateOptions {
                DefaultTableStyle = new PdfTableStyle {
                    RowPageBreakBefore = new[] { false, false, true, false },
                    CellFills = new Dictionary<(int Row, int Column), OfficeColor> { [(3, 0)] = OfficeColor.Red }
                }
            }
        });
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(export.ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        Assert.Equal(new[] { "AB", "CD" }, pdf.GetPages().Select(page => string.Concat(page.Letters.Where(letter => char.IsUpper(letter.Value[0])).Select(letter => letter.Value))));
        var fill = Assert.Single(pdf.GetPages().SelectMany(page => page.Paths.Select(path => (page.Number, Path: path)))
            .Where(item => item.Path.IsFilled && item.Path.FillColor?.ToRGBValues() == (1D, 0D, 0D)));
        double row = pdf.GetPage(2).Letters.Single(letter => letter.Value == "D").StartBaseLine.Y;
        Assert.Equal(2, fill.Number);
        var bounds = fill.Path.GetBoundingRectangle()!.Value;
        Assert.InRange(row, bounds.Bottom, bounds.Top);
    }

    private static string TableRowGroupRow(string properties, params string[] cells) =>
        "<w:tr>" + properties + string.Concat(cells) + "</w:tr>";

    private static string TableRowGroupCell(string paragraphProperties, string text, string cellProperties = "") =>
        "<w:tc><w:tcPr><w:tcW w:w=\"2000\" w:type=\"dxa\"/>" + cellProperties + "</w:tcPr><w:p>" + paragraphProperties +
        "<w:r><w:t>" + text + "</w:t></w:r></w:p></w:tc>";

    private static Dictionary<char, (double X, double Y)> TableRowGroupLetters(string tableProperties, string rows) {
        using WordDocument document = LoadReviewMarkupDocument("<w:tbl><w:tblPr>" + tableProperties +
            "</w:tblPr><w:tblGrid><w:gridCol w:w=\"2000\"/><w:gridCol w:w=\"2000\"/></w:tblGrid>" + rows + "</w:tbl><w:p/>");
        using PdfDocument export = document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false });
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(export.ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        Page page = pdf.GetPage(1);
        return page.Letters.Where(letter => char.IsUpper(letter.Value[0])).ToDictionary(letter => letter.Value[0],
            letter => (letter.StartBaseLine.X, page.Height - letter.StartBaseLine.Y));
    }
}
