using System.Globalization;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Excel {
    [Fact]
    public void FormulaEvaluator_FDistributionsMatchDesktopExcelCaches() {
        string fixtures = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus");
        string source = Path.Combine(fixtures, "f-weibull-confidence-native.xlsx");
        string output = Path.Combine(_directoryWithFiles, "f-distributions.xlsx");
        using (var workbook = ExcelDocument.Load(source)) {
            workbook.ClearCachedFormulaResults();
            workbook.Calculate();
            workbook.Save(output);
        }

        var qualification = File.ReadLines(Path.Combine(fixtures, "f-distributions-qualification.tsv"))
            .Select(line => line.Split('\t')).ToDictionary(fields => fields[0], fields => fields[1], StringComparer.Ordinal);
        using var native = SpreadsheetDocument.Open(source, false);
        using var recalculated = SpreadsheetDocument.Open(output, false);
        var expected = ReadFDistributionCells(native);
        var actual = ReadFDistributionCells(recalculated).ToDictionary(cell => cell.CellReference!.Value!);
        int compared = 0;
        foreach (Cell oracle in expected) {
            string address = oracle.CellReference!.Value!;
            if (oracle.CellFormula is null || address.Length < 2 || address[0] != 'B' || !char.IsDigit(address[1])) continue;
            qualification.TryGetValue(address, out string? setting);
            if (setting == "exclude") continue;
            string location = $"F!{address} ({oracle.CellFormula.Text})";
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
                double tolerance = setting == null ? 2e-14 : double.Parse(setting, CultureInfo.InvariantCulture);
                Assert.True(Math.Abs(actualNumber - expectedNumber) <= Math.Abs(expectedNumber) * tolerance,
                    $"{location} yielded {after}, expected {before}.");
            } else {
                Assert.True(before == after, $"{location} yielded {after}, expected {before}.");
            }
            compared++;
        }
        Assert.Equal(353, compared);
    }

    private static IEnumerable<Cell> ReadFDistributionCells(SpreadsheetDocument document) {
        var workbook = document.WorkbookPart!;
        var sheet = workbook.Workbook!.Sheets!.Elements<Sheet>().Single(candidate => candidate.Name!.Value == "F");
        return ((WorksheetPart)workbook.GetPartById(sheet.Id!)).Worksheet!.GetFirstChild<SheetData>()!.Descendants<Cell>();
    }
}
