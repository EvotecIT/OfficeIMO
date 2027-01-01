using OfficeIMO.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

public partial class Word {
    // H: header, B: plain body row, D: banded body row, C: a cell with a fill of its own in the style, S: shading in the document,
    // N: nested table, whose first row is a header of its own, A: text that asks for the automatic color, R: text with a color.
    [Theory]
    [InlineData(false, "H111 S000 A111 R100 B000 D111 C111 N111")]
    [InlineData(true, "H110 S110 A111 R100 B000 D111 C111 N110")]
    public void SaveAsPdf_AutomaticTextIsReadableOnTheFillsOfTheDefaultTableStyle(bool headerText, string expected) {
        static string Cell(string content, string properties = "") => $"<w:tc><w:tcPr><w:tcW w:w=\"2000\" w:type=\"dxa\"/>{properties}</w:tcPr>{content}</w:tc>";
        static string Text(char value, string run = "") => $"<w:p><w:r><w:rPr>{run}</w:rPr><w:t>{value}</w:t></w:r></w:p>";
        static string Table(int columns, string rows) => "<w:tbl><w:tblPr><w:tblW w:w=\"0\" w:type=\"auto\"/></w:tblPr><w:tblGrid>" +
            string.Concat(Enumerable.Repeat("<w:gridCol w:w=\"2000\"/>", columns)) + $"</w:tblGrid>{rows}</w:tbl>";
        string body = Table(4, "<w:tr><w:trPr><w:tblHeader/></w:trPr>" + Cell(Text('H')) + Cell(Text('S'), "<w:shd w:val=\"clear\" w:color=\"auto\" w:fill=\"F0F0F0\"/>") +
                Cell(Text('A', "<w:color w:val=\"auto\"/>")) + Cell(Text('R', "<w:color w:val=\"FF0000\"/>")) + "</w:tr><w:tr>" +
            Cell(Text('B')) + Cell(Text('C')) + Cell("<w:p/>") + Cell("<w:p/>") + "</w:tr><w:tr>" +
            Cell(Text('D')) + Cell(Table(1, "<w:tr>" + Cell(Text('N')) + "</w:tr>") + "<w:p/>") + Cell("<w:p/>") + Cell("<w:p/>") + "</w:tr>") + "<w:p/>";
        var style = new PdfTableStyle {
            HeaderFill = OfficeColor.Parse("102040"), BandedRowFill = OfficeColor.Parse("101010"),
            HeaderTextColor = headerText ? OfficeColor.Parse("FFFF00") : null,
            CellFills = new Dictionary<(int Row, int Column), OfficeColor> { [(1, 1)] = OfficeColor.Parse("000060") }
        };
        using PdfPigDocument pdf = RenderTextFlow(body, string.Format(TextFlowDefaults, string.Empty), tableStyle: style);
        var colors = pdf.GetPage(1).Letters.Where(letter => char.IsLetter(letter.Value[0])).ToDictionary(letter => letter.Value, letter => letter.Color.ToRGBValues());
        Assert.Equal(expected, string.Join(" ", expected.Split(new[] { ' ' }).Select(item =>
            item[0].ToString() + colors[item[0].ToString()].r + colors[item[0].ToString()].g + colors[item[0].ToString()].b)));
    }

    // N is in a nested table without a fill of its own there, whose style colors its text; H is on the same fill and has no such color.
    [Fact]
    public void SaveAsPdf_ANestedCellTakesItsTextColorFromItsOwnTableOnAThemeFill() {
        static string Row(string content, string properties = "") => $"<w:tr>{properties}<w:tc><w:tcPr><w:tcW w:w=\"4000\" w:type=\"dxa\"/></w:tcPr>{content}</w:tc></w:tr>";
        static string Text(char value) => $"<w:p><w:r><w:t>{value}</w:t></w:r></w:p>";
        static string Table(string rows) => "<w:tbl><w:tblPr><w:tblW w:w=\"0\" w:type=\"auto\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"4000\"/></w:tblGrid>" + rows + "</w:tbl>";
        const string header = "<w:trPr><w:tblHeader/></w:trPr>";
        string body = Table(Row(Text('H') + Table(Row(Text('M'), header) + Row(Text('N'))) + "<w:p/>", header) + Row(Text('B'))) + "<w:p/>";
        var style = new PdfTableStyle { HeaderFill = OfficeColor.Text, TextColor = OfficeColor.Parse("FF0000") };
        using PdfPigDocument pdf = RenderTextFlow(body, string.Format(TextFlowDefaults, string.Empty), tableStyle: style);
        var colors = pdf.GetPage(1).Letters.Where(letter => char.IsLetter(letter.Value[0])).ToDictionary(letter => letter.Value, letter => letter.Color.ToRGBValues());
        Assert.Equal((1D, 1D, 1D), ((double)colors["H"].r, (double)colors["H"].g, (double)colors["H"].b));
        Assert.Equal((1D, 0D, 0D), ((double)colors["N"].r, (double)colors["N"].g, (double)colors["N"].b));
    }
}
