using System.Globalization;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;
public partial class Excel {
    [Fact]
    public void FormulaEvaluator_CommonDistributionsMatchDesktopExcelCaches() {
        string fixtures = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus");
        string source = Path.Combine(fixtures, "common-distributions-native.xlsx");
        string output = Path.Combine(_directoryWithFiles, "CommonDistributions.xlsx");
        using (var workbook = ExcelDocument.Load(source)) {
            workbook.ClearCachedFormulaResults();
            workbook.Calculate();
            workbook.Save(output);
        }

        using var native = SpreadsheetDocument.Open(source, false);
        using var recalculated = SpreadsheetDocument.Open(output, false);
        string[][] cases = File.ReadAllLines(Path.Combine(fixtures, "common-distributions-cases.tsv"))
            .Select(line => line.Split('\t')).ToArray();
        Assert.Equal(283, cases.Length);
        foreach (var group in cases.GroupBy(fields => fields[0])) {
            var expected = ReadCommonDistributionCells(native, group.Key);
            var actual = ReadCommonDistributionCells(recalculated, group.Key);
            foreach (string[] fields in group) {
                string address = fields[1];
                string location = $"{group.Key}!{address} ({fields[2]})";
                double tolerance = double.Parse(fields[3], CultureInfo.InvariantCulture);
                Assert.True(actual.TryGetValue(address, out Cell? result), $"Missing recalculated cell for {location}.");
                AssertCommonDistributionCache(expected[address], result!, tolerance, location);
            }
        }
    }

    [Fact]
    public void FormulaEvaluator_PoissonMeanBoundariesMatchDesktopExcelCaches() {
        string fixtures = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus");
        string source = Path.Combine(fixtures, "poisson-negative-mean-native.xlsx");
        string output = Path.Combine(_directoryWithFiles, "PoissonMeanBoundaries.xlsx");
        using (var workbook = ExcelDocument.Load(source)) {
            workbook.ClearCachedFormulaResults();
            workbook.Calculate();
            workbook.Save(output);
        }

        using var native = SpreadsheetDocument.Open(source, false);
        using var recalculated = SpreadsheetDocument.Open(output, false);
        var expected = ReadCommonDistributionCells(native, "Poisson").Where(pair => pair.Value.CellFormula != null).ToArray();
        var actual = ReadCommonDistributionCells(recalculated, "Poisson");
        Assert.Equal(184, expected.Length);
        foreach (var pair in expected) {
            Assert.True(actual.TryGetValue(pair.Key, out Cell? result), $"Missing recalculated cell for Poisson!{pair.Key}.");
            AssertCommonDistributionCache(pair.Value, result!, 2e-14, "Poisson!" + pair.Key);
        }
    }

    private static void AssertCommonDistributionCache(Cell expected, Cell actual, double tolerance, string location) {
        Assert.Equal(expected.CellFormula!.Text, actual.CellFormula!.Text);
        CellValues kind = expected.DataType?.Value ?? CellValues.Number;
        Assert.True(kind == (actual.DataType?.Value ?? CellValues.Number), $"Wrong cache type for {location}.");
        Assert.True(actual.CellValue != null, $"Missing cache for {location}.");
        string oracle = expected.CellValue!.Text;
        string result = actual.CellValue!.Text;
        if (kind == CellValues.Number) {
            double before = double.Parse(oracle, CultureInfo.InvariantCulture);
            double after = double.Parse(result, CultureInfo.InvariantCulture);
            Assert.True(Math.Abs(after - before) <= Math.Abs(before) * tolerance, $"{location} yielded {result}, expected {oracle}.");
            return;
        }
        Assert.True(oracle == result, $"{location} yielded {result}, expected {oracle}.");
    }

    private static Dictionary<string, Cell> ReadCommonDistributionCells(SpreadsheetDocument document, string sheetName) {
        var workbook = document.WorkbookPart!;
        var sheet = workbook.Workbook!.Sheets!.Elements<Sheet>().Single(candidate => candidate.Name!.Value == sheetName);
        return ((WorksheetPart)workbook.GetPartById(sheet.Id!)).Worksheet!.GetFirstChild<SheetData>()!.Descendants<Cell>()
            .ToDictionary(cell => cell.CellReference!.Value!);
    }
}
