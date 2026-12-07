using System.Globalization;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Excel {
    [Theory]
    [InlineData("database-functions-native.xlsx", "Results", 'C', 'C', 648)]
    [InlineData("database-tilde-criteria-native.xlsx", "Probe", 'G', 'I', 72)]
    public void FormulaEvaluator_DatabaseFunctionsMatchDesktopExcelCaches(string fixture, string sheetName, char firstColumn,
        char lastColumn, int expectedCount) {
        string source = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus", fixture);
        string output = Path.Combine(_directoryWithFiles, $"database-{sheetName}.xlsx");
        using (var workbook = ExcelDocument.Load(source)) {
            workbook.ClearCachedFormulaResults();
            workbook.Calculate();
            workbook.Save(output);
        }

        using var native = SpreadsheetDocument.Open(source, false);
        using var recalculated = SpreadsheetDocument.Open(output, false);
        var actual = ReadDatabaseOracleCells(recalculated, sheetName).ToDictionary(cell => cell.CellReference!.Value!);
        int compared = 0;
        foreach (Cell oracle in ReadDatabaseOracleCells(native, sheetName)) {
            string address = oracle.CellReference!.Value!;
            if (oracle.CellFormula is null || address.Length < 2 || address[0] < firstColumn
                || address[0] > lastColumn || !char.IsDigit(address[1])) continue;
            int row = int.Parse(address.Substring(1), CultureInfo.InvariantCulture);
            // These criteria explicitly depend on the Excel producer's decimal separator.
            if (sheetName == "Results" && row is >= 230 and <= 253) continue;
            string location = $"{sheetName}!{address} ({oracle.CellFormula.Text})";
            Assert.True(actual.TryGetValue(address, out Cell? result), $"Missing recalculated cell for {location}.");
            Assert.Equal(oracle.CellFormula.Text, result!.CellFormula!.Text);
            CellValues kind = oracle.DataType?.Value ?? CellValues.Number;
            Assert.True(kind == (result.DataType?.Value ?? CellValues.Number), $"Wrong cache type for {location}.");
            Assert.True(result.CellValue != null, $"Missing cache value for {location}.");
            string before = oracle.CellValue!.Text;
            string after = result.CellValue!.Text;
            if (kind == CellValues.Number) {
                double expected = double.Parse(before, CultureInfo.InvariantCulture);
                double parsed = double.Parse(after, CultureInfo.InvariantCulture);
                Assert.True(Math.Abs(parsed - expected) <= Math.Abs(expected) * 2e-14,
                    $"{location} yielded {after}, expected {before}.");
            } else {
                Assert.True(before == after, $"{location} yielded {after}, expected {before}.");
            }
            compared++;
        }
        Assert.Equal(expectedCount, compared);
    }

    private static IEnumerable<Cell> ReadDatabaseOracleCells(SpreadsheetDocument document, string sheetName) {
        var workbook = document.WorkbookPart!;
        var sheet = workbook.Workbook!.Sheets!.Elements<Sheet>().Single(candidate => candidate.Name!.Value == sheetName);
        return ((WorksheetPart)workbook.GetPartById(sheet.Id!)).Worksheet!.GetFirstChild<SheetData>()!.Descendants<Cell>();
    }
}
