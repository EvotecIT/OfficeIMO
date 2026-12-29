using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public class ExcelWorkbookWriterFormulaTests {
    [Fact]
    public void WriterFormulasAreStoredAndCalculatedLikeCellFormulas() {
        string[] formulas = { "=A2*2", "IF(A2>1,\"<a & b>\",\"ż\")", "=XLOOKUP(2,A2:A3,A2:A3)", "=SUM(MAP({1,4},SQRT))" };
        using var streamed = new MemoryStream();
        using (var writer = ExcelDocument.CreateWriter(streamed, new ExcelWriterOptions { LeaveOpen = true, CreateTable = true })) {
            writer.WriteTable("Data", new[] { 1, 2 }, new[] { "Value", "Double", "Text", "Found", "Roots" }, (row, value) => {
                row.Write(value);
                foreach (string formula in formulas) row.WriteFormula(formula);
            });
        }

        using var edited = new MemoryStream();
        using (var document = ExcelDocument.Create()) {
            ExcelSheet sheet = document.AddSheet("Data");
            for (int column = 0; column < formulas.Length; column++) sheet.Cell(2, column + 2).Formula(formulas[column]);
            document.Save(edited);
        }

        Assert.Equal(StoredFormulas(edited, 2), StoredFormulas(streamed, 2));

        streamed.Position = 0;
        using var loaded = ExcelDocument.Load(streamed);
        loaded.Calculate();
        ExcelSheet data = loaded.Sheets[0];
        Assert.Equal(2d, data.Cell("B2").GetValue<double>());
        Assert.Equal("ż", data.Cell("C2").GetValue<string>());
        Assert.Equal(2d, data.Cell("D3").GetValue<double>());
        Assert.Equal(3d, data.Cell("E2").GetValue<double>());
    }

    [Theory]
    [InlineData(ExcelFileFormat.Xlsx, "=SEQUENCE(3)")]
    [InlineData(ExcelFileFormat.Xlsx, "=UNIQUE(A2:A4)*2")]
    [InlineData(ExcelFileFormat.Xlsx, "=[Other.xlsx]Sheet1!A1")]
    [InlineData(ExcelFileFormat.Xlsb, "=A2*2")]
    [InlineData(ExcelFileFormat.Xls, "=A2*2")]
    public void UnsupportedWriterFormulaKeepsTheRowPosition(ExcelFileFormat format, string formula) {
        using var output = new MemoryStream();
        using (var writer = ExcelDocument.CreateWriter(output, new ExcelWriterOptions { Format = format, LeaveOpen = true })) {
            writer.WriteTable("Data", new[] { 1 }, new[] { "First", "Second" }, (row, value) => {
                row.Write(value);
                Assert.Throws<NotSupportedException>(() => row.WriteFormula(formula));
                row.Write(5);
            });
        }

        using var reader = ExcelDocument.OpenReader(output.ToArray());
        Assert.True(reader.Read());
        Assert.Equal(5d, reader.GetDouble(1));
    }

    [Fact]
    public void EmptyOrOverlongWriterFormulaKeepsTheRowPosition() {
        using var output = new MemoryStream();
        using (var writer = ExcelDocument.CreateWriter(output, new ExcelWriterOptions { LeaveOpen = true })) {
            writer.WriteTable("Data", new[] { 1 }, new[] { "First", "Second" }, (row, value) => {
                row.Write(value);
                Assert.Throws<ArgumentException>(() => row.WriteFormula("="));
                Assert.Throws<ArgumentException>(() => row.WriteFormula("=" + string.Concat(Enumerable.Repeat("1+", 4096)) + "1"));
                row.Write(5);
            });
        }

        using var reader = ExcelDocument.OpenReader(output.ToArray());
        Assert.True(reader.Read());
        Assert.Equal(5d, reader.GetDouble(1));
    }

    private static string?[] StoredFormulas(MemoryStream workbook, uint row) {
        workbook.Position = 0;
        using var package = SpreadsheetDocument.Open(workbook, false);
        return package.WorkbookPart!.WorksheetParts.Single().Worksheet!.Descendants<Row>().Single(item => item.RowIndex?.Value == row)
            .Elements<Cell>().Where(cell => cell.CellFormula != null).Select(cell => cell.OuterXml).ToArray();
    }
}
