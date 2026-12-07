using System.Globalization;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Excel {
    [Theory]
    [InlineData('B', 87)]
    [InlineData('C', 84)]
    [InlineData('D', 84)]
    public void FormulaEvaluator_GammaMatchesDesktopExcelCaches(char column, int expectedCount) {
        string source = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus", "gamma-erf-threshold-native.xlsx");
        string output = Path.Combine(_directoryWithFiles, $"gamma-{column}.xlsx");
        using (var workbook = ExcelDocument.Load(source)) {
            workbook.ClearCachedFormulaResults();
            workbook.Calculate();
            workbook.Save(output);
        }

        using var native = SpreadsheetDocument.Open(source, false);
        using var recalculated = SpreadsheetDocument.Open(output, false);
        var actual = ReadGammaOracleCells(recalculated).ToDictionary(cell => cell.CellReference!.Value!);
        int compared = 0;
        foreach (Cell oracle in ReadGammaOracleCells(native)) {
            string address = oracle.CellReference!.Value!;
            if (oracle.CellFormula is null || address.Length < 2 || address[0] != column || !char.IsDigit(address[1])) continue;
            int row = int.Parse(address.Substring(1), CultureInfo.InvariantCulture);
            // These cells depend on regional number text or nested UNICHAR and VALUE.
            if (row is 62 or 63 or 66 or 76 or 77 or 80 or 81 or 89 or 90 or 91 or 94 or 95) continue;
            string location = $"Gamma!{address} ({oracle.CellFormula.Text})";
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

    private static IEnumerable<Cell> ReadGammaOracleCells(SpreadsheetDocument document) {
        var workbook = document.WorkbookPart!;
        var sheet = workbook.Workbook!.Sheets!.Elements<Sheet>().Single(candidate => candidate.Name!.Value == "Gamma");
        return ((WorksheetPart)workbook.GetPartById(sheet.Id!)).Worksheet!.GetFirstChild<SheetData>()!.Descendants<Cell>();
    }
}
