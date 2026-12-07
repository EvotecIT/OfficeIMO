using System.Globalization;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Excel {
    [Theory]
    [InlineData("trigonometry", "D", 235)]
    [InlineData("trigonometry-boundaries", "E", 763)]
    [InlineData("trigonometry-boundaries", "F", 763)]
    public void FormulaEvaluator_TrigonometryMatchesDesktopExcelCaches(string fixture, string column, int expectedCount) {
        string fixtures = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus");
        string source = Path.Combine(fixtures, fixture + "-native.xlsx");
        string output = Path.Combine(_directoryWithFiles, $"{fixture}-{column}.xlsx");
        using (var workbook = ExcelDocument.Load(source)) {
            workbook.ClearCachedFormulaResults();
            workbook.Calculate();
            workbook.Save(output);
        }

        var exclusions = new HashSet<string>(File.ReadLines(Path.Combine(fixtures, "trigonometry-native-exclusions.tsv"))
            .Select(line => line.Split('\t')).Where(fields => fields[0] == fixture).Select(fields => fields[1]), StringComparer.Ordinal);
        using var native = SpreadsheetDocument.Open(source, false);
        using var recalculated = SpreadsheetDocument.Open(output, false);
        var expected = ReadTrigonometryCells(native);
        var actual = ReadTrigonometryCells(recalculated).ToDictionary(cell => cell.CellReference!.Value!);
        int compared = 0;
        foreach (Cell oracle in expected) {
            string address = oracle.CellReference!.Value!;
            if (oracle.CellFormula is null || !address.StartsWith(column, StringComparison.Ordinal)
                || address.Length <= column.Length || !char.IsDigit(address[column.Length]) || exclusions.Contains(address)) continue;
            string location = $"{fixture}!{address} ({oracle.CellFormula.Text})";
            Assert.True(actual.TryGetValue(address, out Cell? result), $"Missing recalculated cell for {location}.");
            Assert.Equal(oracle.CellFormula.Text, result!.CellFormula!.Text);
            CellValues kind = oracle.DataType?.Value ?? CellValues.Number;
            Assert.True(kind == (result.DataType?.Value ?? CellValues.Number), $"Wrong cache type for {location}.");
            Assert.True(result.CellValue != null, $"Missing cache value for {location}.");
            string before = oracle.CellValue!.Text;
            string after = result.CellValue!.Text;
            if (kind == CellValues.Number) {
                double expectedNumber = double.Parse(before, CultureInfo.InvariantCulture);
                double actualNumber = double.Parse(after, CultureInfo.InvariantCulture);
                Assert.True(Math.Abs(actualNumber - expectedNumber) <= Math.Abs(expectedNumber) * 2e-14,
                    $"{location} yielded {after}, expected {before}.");
            } else {
                Assert.True(before == after, $"{location} yielded {after}, expected {before}.");
            }
            compared++;
        }
        Assert.Equal(expectedCount, compared);
    }

    private static IEnumerable<Cell> ReadTrigonometryCells(SpreadsheetDocument document) {
        var workbook = document.WorkbookPart!;
        var sheet = workbook.Workbook!.Sheets!.Elements<Sheet>().Single(candidate => candidate.Name!.Value == "Cases");
        return ((WorksheetPart)workbook.GetPartById(sheet.Id!)).Worksheet!.GetFirstChild<SheetData>()!.Descendants<Cell>();
    }
}
