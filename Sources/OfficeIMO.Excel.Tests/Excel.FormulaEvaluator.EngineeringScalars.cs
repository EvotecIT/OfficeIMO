using System.Globalization;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Excel {
    [Theory]
    [InlineData("ErrorFunctions", 'B', 129)]
    [InlineData("ErrorFunctions", 'C', 81)]
    [InlineData("ErrorFunctions", 'D', 80)]
    [InlineData("ErrorFunctions", 'E', 80)]
    [InlineData("Thresholds", 'B', 85)]
    [InlineData("Thresholds", 'C', 86)]
    public void FormulaEvaluator_EngineeringScalarsMatchDesktopExcelCaches(string sheetName, char column, int expectedCount) {
        string source = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus", "gamma-erf-threshold-native.xlsx");
        string output = Path.Combine(_directoryWithFiles, $"engineering-scalars-{sheetName}-{column}.xlsx");
        using (var workbook = ExcelDocument.Load(source)) {
            workbook.ClearCachedFormulaResults();
            workbook.Calculate();
            workbook.Save(output);
        }

        using var native = SpreadsheetDocument.Open(source, false);
        using var recalculated = SpreadsheetDocument.Open(output, false);
        var actual = ReadEngineeringScalarOracleCells(recalculated, sheetName).ToDictionary(cell => cell.CellReference!.Value!);
        int compared = 0;
        foreach (Cell oracle in ReadEngineeringScalarOracleCells(native, sheetName)) {
            string address = oracle.CellReference!.Value!;
            if (oracle.CellFormula is null || address.Length < 2 || address[0] != column || !char.IsDigit(address[1])) continue;
            int row = int.Parse(address.Substring(1), CultureInfo.InvariantCulture);
            // These cells depend on regional number text or nested UNICHAR and VALUE.
            if (sheetName == "ErrorFunctions") {
                if (row is 81 or 82 or 85 or 95 or 96 or 99 or 100 or 108 or 109 or 110) continue;
                if (column == 'B' && row is 123 or 124 or 136 or 137) continue;
            } else if (row is 37 or 40 or 51 or 54 or 55 or 63 or 64 or 65 or 79 or 92) {
                continue;
            }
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
                // The ERFC(26.2) tail is roughly 1.6e-300, where a few digits depend on the exponential reduction.
                double tolerance = sheetName == "ErrorFunctions" && column is 'D' or 'E' && row == 27 ? 3e-14 : 2e-14;
                Assert.True(Math.Abs(parsed - expected) <= Math.Abs(expected) * tolerance,
                    $"{location} yielded {after}, expected {before}.");
            } else {
                Assert.True(before == after, $"{location} yielded {after}, expected {before}.");
            }
            compared++;
        }
        Assert.Equal(expectedCount, compared);
    }

    private static IEnumerable<Cell> ReadEngineeringScalarOracleCells(SpreadsheetDocument document, string sheetName) {
        var workbook = document.WorkbookPart!;
        var sheet = workbook.Workbook!.Sheets!.Elements<Sheet>().Single(candidate => candidate.Name!.Value == sheetName);
        return ((WorksheetPart)workbook.GetPartById(sheet.Id!)).Worksheet!.GetFirstChild<SheetData>()!.Descendants<Cell>();
    }
}
