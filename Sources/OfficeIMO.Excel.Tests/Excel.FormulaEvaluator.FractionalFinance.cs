using System.Globalization;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;
public partial class Excel {
    [Fact]
    public void FormulaEvaluator_FractionalFinanceMatchesDesktopExcelCaches() {
        string source = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus", "fractional-dollars-ispmt.xlsx");
        string output = Path.Combine(_directoryWithFiles, "FractionalFinanceRecalculated.xlsx");
        using (var workbook = ExcelDocument.Load(source)) {
            // Keep the native input caches, including the error from VALUE("x").
            foreach (string sheet in new[] { "DOLLARDE", "DOLLARFR", "ISPMT" })
                workbook[sheet].ClearCachedFormulaResults();
            workbook.Calculate();
            workbook.Save(output);
        }

        using var native = SpreadsheetDocument.Open(source, false);
        using var actual = SpreadsheetDocument.Open(output, false);
        AssertFractionalFinanceSheet(native.WorkbookPart!, actual.WorkbookPart!, "DOLLARDE", 64);
        AssertFractionalFinanceSheet(native.WorkbookPart!, actual.WorkbookPart!, "DOLLARFR", 62);
        AssertFractionalFinanceSheet(native.WorkbookPart!, actual.WorkbookPart!, "ISPMT", 53);
    }

    private static void AssertFractionalFinanceSheet(WorkbookPart native, WorkbookPart recalculated,
        string name, int expectedCount) {
        var actual = ReadFractionalFinanceCells(recalculated, name).ToDictionary(cell => cell.CellReference!.Value!);
        var expected = ReadFractionalFinanceCells(native, name).Where(cell => cell.CellFormula != null).ToArray();
        Assert.Equal(expectedCount, expected.Length);
        foreach (Cell oracle in expected) {
            string address = oracle.CellReference!.Value!;
            Assert.True(actual.TryGetValue(address, out Cell? result) && result.CellValue != null,
                $"Missing recalculated cache at {name}!{address}.");
            CellValues kind = oracle.DataType?.Value ?? CellValues.Number;
            Assert.True(kind == (result!.DataType?.Value ?? CellValues.Number),
                $"{name}!{address} has the wrong cache type for {oracle.CellFormula!.Text}.");
            if (kind == CellValues.Number) {
                double expectedValue = double.Parse(oracle.CellValue!.Text, CultureInfo.InvariantCulture);
                double actualValue = double.Parse(result.CellValue!.Text, CultureInfo.InvariantCulture);
                Assert.True(Math.Abs(actualValue - expectedValue) <= Math.Abs(expectedValue) * 4e-15,
                    FormattableString.Invariant($"{name}!{address} yielded {actualValue:R}, expected {expectedValue:R}."));
            } else {
                Assert.Equal(oracle.CellValue!.Text, result.CellValue!.Text);
            }
        }
    }

    private static IEnumerable<Cell> ReadFractionalFinanceCells(WorkbookPart part, string name) {
        var sheet = part.Workbook!.Sheets!.Elements<Sheet>().Single(item => item.Name!.Value == name);
        return ((WorksheetPart)part.GetPartById(sheet.Id!.Value!)).Worksheet!.Descendants<Cell>();
    }
}
