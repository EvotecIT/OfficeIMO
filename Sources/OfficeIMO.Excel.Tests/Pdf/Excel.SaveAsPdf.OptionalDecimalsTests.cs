using OfficeIMO.Excel;
using OfficeIMO.Excel.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Excel {
    [Theory]
    [InlineData(-0.5d, "0.###%;[Red]0.###%", "50%", true)]
    [InlineData(0.5d, "0.###%;[Red]0.###%", "50%", false)]
    [InlineData(-0.5d, "0.###%;[Red](0.###%)", "(50%)", true)]
    [InlineData(0.5d, "0.###%\"[Red]\"", "50%[Red]", false)]
    public void Numeric_format_color_preserves_negative_display_semantics_in_pdf(double value, string format, string expected, bool red) {
        using var workbook = ExcelDocument.Create();
        workbook.AddSheet("Formats").Cell(1, 1).Value(value).NumberFormat(format).FontColor(global::OfficeIMO.OfficeColor.Parse("0000FF"));
        using var saved = new MemoryStream(); workbook.Save(saved); saved.Position = 0;
        using var reopened = ExcelDocument.Load(saved);
        byte[] bytes = reopened.ToPdf(new ExcelPdfExportOptions { IncludeSheetHeadings = false, HeaderRowCount = 0 }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        Assert.Equal(expected, Assert.Single(pdf.GetPages()).Text.Trim());
        string operators = PdfOperatorSearchText.From(bytes);
        Assert.Equal(red, operators.Contains("1 0 0 rg", StringComparison.Ordinal));
        Assert.Equal(!red, operators.Contains("0 0 1 rg", StringComparison.Ordinal));
    }

    [Theory]
    [InlineData(0.5d, "0.###############%", "50%")]
    [InlineData(0d, "0.###%", "0%")]
    [InlineData(0.125d, "0.###%", "12.5%")]
    [InlineData(0.5d, "0.00%", "50.00%")]
    [InlineData(1234.5d, "#,##0.###", "1,234.5")]
    [InlineData(1d, "0.0##", "1.0")]
    [InlineData(-0.5d, "0.###%;[Red](0.###%)", "(50%)")]
    [InlineData(-0.5d, "0.###%;[Red]0.###%", "50%")]
    [InlineData(5d, "0\"%\"", "5%")]
    [InlineData(1234d, "#,##0;0;0;@;[>0]0\"extra\"", "1,234")]
    [InlineData(1234.5d, "\"$\"0.00", "$1234.50")]
    [InlineData(1234.5d, "\\$0.00", "$1234.50")]
    [InlineData(1234.5d, "0.00\" £\"", "1234.50 £")]
    [InlineData(1234.5d, "\"€\"0.00", "€1234.50")]
    [InlineData(1234.5d, "\"$\"#,##0.00", "$1,234.50")]
    [InlineData(12.345d, "\"$\"0.00%", "$1234.50%")]
    public void Saved_numeric_formats_use_shared_display_semantics_in_pdf(double value, string format, string expected) {
        using var workbook = ExcelDocument.Create();
        ExcelSheet sheet = workbook.AddSheet("Formats");
        sheet.Cell(1, 1).Value(value).NumberFormat(format);
        // Wide enough that Excel would show the formatted value rather than "####".
        sheet.ColumnWidth(1, ExcelColumnWidth.Characters(20));
        using var saved = new MemoryStream(); workbook.Save(saved); saved.Position = 0;
        using var reopened = ExcelDocument.Load(saved);
        byte[] bytes = reopened.ToPdf(new ExcelPdfExportOptions { IncludeSheetHeadings = false, HeaderRowCount = 0 }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        Assert.Equal(expected, Assert.Single(pdf.GetPages()).Text.Trim());
    }

    [Theory]
    [InlineData("-5", "0;[Red]0;0;@", false)]
    [InlineData("-5", "0;[Red]0;0;@", true)]
    [InlineData("05", "0;[Red]0;0;@", false)]
    [InlineData("0.5", "0.##%", false)]
    [InlineData("1.5", "[h]:mm", false)]
    [InlineData("45292", "yyyy-mm-dd", false)]
    public void Numeric_looking_text_keeps_its_type_and_font_color_in_pdf(string value, string format, bool formula) {
        using var workbook = ExcelDocument.Create();
        ExcelSheet sheet = workbook.AddSheet("Text");
        if (formula) sheet.CellFormulaWithTextCache(1, 1, "=\"" + value + "\"", value);
        else sheet.Cell(1, 1).Value(value);
        sheet.Cell(1, 1).NumberFormat(format).FontColor(global::OfficeIMO.OfficeColor.Parse("0000FF"));
        using var saved = new MemoryStream(); workbook.Save(saved); saved.Position = 0;
        using var reopened = ExcelDocument.Load(saved);
        byte[] bytes = reopened.ToPdf(new ExcelPdfExportOptions { IncludeSheetHeadings = false, HeaderRowCount = 0 }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        Assert.Equal(value, Assert.Single(pdf.GetPages()).Text.Trim());
        string operators = PdfOperatorSearchText.From(bytes);
        Assert.Contains("0 0 1 rg", operators, StringComparison.Ordinal);
        Assert.DoesNotContain("1 0 0 rg", operators, StringComparison.Ordinal);
    }
}
