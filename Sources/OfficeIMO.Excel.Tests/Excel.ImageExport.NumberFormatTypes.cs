using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public partial class ExcelImageExportTests {
    [Theory]
    [InlineData(false, false)]
    [InlineData(true, false)]
    [InlineData(false, true)]
    [InlineData(true, true)]
    public void Image_number_formats_preserve_text_and_formula_text_types(bool formula, bool merged) {
        using var workbook = ExcelDocument.Create();
        ExcelSheet sheet = workbook.AddSheet("Text");
        if (formula) sheet.CellFormulaWithTextCache(1, 1, "=\"-5\"", "-5");
        else sheet.Cell(1, 1).Value("-5");
        sheet.Cell(1, 1).NumberFormat("0;[Red]0;0;@").Color(global::OfficeIMO.OfficeColor.Parse("0000FF"));
        if (merged) sheet.Range("A1:B1").Merge();
        using var saved = new MemoryStream(); workbook.Save(saved); saved.Position = 0;
        using var reopened = ExcelDocument.Load(saved);
        // Selecting B1 exercises recovery of a merged origin outside the range.
        ExcelRange range = reopened.Sheets[0].Range(merged ? "B1:B1" : "A1:A1");
        ExcelVisualCell cell = Assert.Single(range.CreateVisualSnapshot().Cells, c => c.Column == 1);
        Assert.Equal("-5", cell.Text);
        Assert.Equal(ExcelVisualCellValueKind.Text, cell.ValueKind);
        Assert.Equal("0000FF", cell.Style.FontColorHex);
        if (formula) Assert.IsType<string>(reopened.Sheets[0].Cell(1, 1).GetValue().Value);
        Assert.Contains(">-5</text>", System.Text.Encoding.UTF8.GetString(range.ToImage(new ExcelImageExportOptions { Format = OfficeIMO.Drawing.OfficeImageExportFormat.Svg }).Bytes), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("\"$\"0.00", "$1234.50")]
    [InlineData("\"$\"#,##0.00", "$1,234.50")]
    public void Image_currency_grouping_uses_the_format_placeholders(string format, string expected) {
        using var workbook = ExcelDocument.Create();
        ExcelSheet sheet = workbook.AddSheet("Numeric");
        sheet.Cell(1, 1).Value(1234.5d).NumberFormat(format);
        sheet.Cell(2, 1).Value(1234.5d);
        sheet.Cell(2, 1).Formula("=1234.5");
        sheet.Cell(2, 1).NumberFormat(format);
        using var saved = new MemoryStream(); workbook.Save(saved); saved.Position = 0;
        using var reopened = ExcelDocument.Load(saved);
        ExcelRange range = reopened.Sheets[0].Range("A1:A2");
        Assert.All(range.CreateVisualSnapshot().Cells, cell => {
            Assert.Equal(expected, cell.Text);
            Assert.Equal(ExcelVisualCellValueKind.Number, cell.ValueKind);
        });
        Assert.Contains(">" + expected + "</text>", System.Text.Encoding.UTF8.GetString(range.ToImage(new ExcelImageExportOptions { Format = OfficeIMO.Drawing.OfficeImageExportFormat.Svg }).Bytes), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(-0.5d, "0.###%;[Red]0.###%", false, "FF0000")]
    [InlineData(0.5d, "0.###%;[Red]0.###%", false, "0000FF")]
    [InlineData(-0.5d, "0.###%;[Red](0.###%)", true, "FF0000")]
    [InlineData(0.5d, "0.###%\"[Red]\"", false, "0000FF")]
    public void Image_format_color_uses_the_numeric_value_selected_section(double value, string format, bool merged, string color) {
        using var workbook = ExcelDocument.Create();
        ExcelSheet sheet = workbook.AddSheet("Colors");
        sheet.Cell(1, 1).Value(value).NumberFormat(format).Color(global::OfficeIMO.OfficeColor.Parse("0000FF"));
        if (merged) sheet.Range("A1:B1").Merge();
        ExcelRange range = sheet.Range(merged ? "B1:B1" : "A1:A1");
        Assert.Equal(color, Assert.Single(range.CreateVisualSnapshot().Cells, c => c.Column == 1).Style.FontColorHex);
        Assert.Contains("fill=\"#" + color + "\"", System.Text.Encoding.UTF8.GetString(range.ToImage(new ExcelImageExportOptions { Format = OfficeIMO.Drawing.OfficeImageExportFormat.Svg }).Bytes), StringComparison.OrdinalIgnoreCase);
        Assert.Equal("0000FF", sheet.Cell(1, 1).GetStyle().FontColorHex);
    }

    [Fact]
    public void Image_percentage_overflow_retains_finite_raw_value() {
        using var workbook = ExcelDocument.Create();
        ExcelSheet sheet = workbook.AddSheet("Large");
        sheet.Cell(1, 1).Value(1e308).NumberFormat("0.00%");
        using var saved = new MemoryStream(); workbook.Save(saved); saved.Position = 0;
        using var reopened = ExcelDocument.Load(saved);
        Assert.Equal("1E+308", Assert.Single(reopened.Sheets[0].Range("A1:A1").CreateVisualSnapshot().Cells).Text);
        Assert.Equal(1e308, reopened.Sheets[0].Cell(1, 1).GetValue().Value);
    }

}
