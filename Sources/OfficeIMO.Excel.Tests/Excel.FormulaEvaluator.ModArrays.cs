using System.Globalization;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;
public partial class Excel {
    [Fact]
    public void FormulaEvaluator_ModArraysMatchesDesktopExcelCaches() {
        string fixtures = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus");
        string source = Path.Combine(fixtures, "mod-arrays-native.xlsx");
        string output = Path.Combine(_directoryWithFiles, "ModArrays.xlsx");
        using (var workbook = ExcelDocument.Load(source)) {
            workbook.ClearCachedFormulaResults();
            workbook.Calculate();
            workbook.Save(output);
        }

        using var native = SpreadsheetDocument.Open(source, false);
        using var recalculated = SpreadsheetDocument.Open(output, false);
        using var nativeValues = ExcelDocumentReader.Open(source);
        using var recalculatedValues = ExcelDocumentReader.Open(output);
        int checkedSpills = 0;
        var cases = File.ReadAllLines(Path.Combine(fixtures, "mod-arrays-cases.tsv"))
            .Select(line => line.Split('\t')).ToArray();
        Assert.Equal(75, cases.Length);
        foreach (var group in cases.GroupBy(fields => fields[0])) {
            string sheetName = group.Key;
            var expected = ReadModArraysOracleCells(native, sheetName);
            var actual = ReadModArraysOracleCells(recalculated, sheetName);
            foreach (string[] fields in group) {
                string anchor = fields[1];
                string testCase = fields[2];
                string location = $"{sheetName}!{anchor} ({testCase})";
                Cell oracle = expected[anchor];
                Assert.True(actual.TryGetValue(anchor, out Cell? result), $"Missing recalculated anchor for {location}.");
                Assert.Equal(oracle.CellFormula!.Text, result!.CellFormula!.Text);
                if (sheetName == "Spill and CSE" && testCase.StartsWith("grid-blocked-", StringComparison.Ordinal)) {
                    string singleCell = anchor + ":" + anchor;
                    Assert.Equal("#SPILL!", nativeValues.GetSheet(sheetName).ReadRange(singleCell)[0, 0]);
                    Assert.Equal("#SPILL!", recalculatedValues.GetSheet(sheetName).ReadRange(singleCell)[0, 0]);
                    checkedSpills++;
                }

                string range = oracle.CellFormula.Reference?.Value ?? anchor;
                string actualRange = result.CellFormula.Reference?.Value ?? anchor;
                Assert.Equal(NormalizeModArraysOracleRange(range, anchor), NormalizeModArraysOracleRange(actualRange, anchor));
                if (!ExcelA1.TryParseRange(range, out int r1, out int c1, out int r2, out int c2)) {
                    (r1, c1) = ExcelA1.ParseCellRef(anchor);
                    (r2, c2) = (r1, c1);
                }
                for (int row = r1; row <= r2; row++) {
                    for (int col = c1; col <= c2; col++) {
                        string address = ExcelA1.CellReference(row, col);
                        Assert.True(actual.TryGetValue(address, out Cell? recalculatedCell), $"Missing {location} result at {address}.");
                        AssertModArraysCache(expected[address], recalculatedCell!, location + " " + address);
                    }
                }
            }
        }
        Assert.Equal(2, checkedSpills);
    }

    [Theory]
    [InlineData("grid", 1488)]
    [InlineData("fractional", 1736)]
    public void FormulaEvaluator_ModPrecisionMatchesDesktopExcelCaches(string workload, int caseCount) {
        string fixtures = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus");
        string source = Path.Combine(fixtures, "mod-precision-" + workload + ".xlsx");
        string output = Path.Combine(_directoryWithFiles, "ModPrecision_" + workload + ".xlsx");
        using (var workbook = ExcelDocument.Load(source)) {
            workbook.ClearCachedFormulaResults();
            workbook.Calculate();
            workbook.Save(output);
        }

        using var native = SpreadsheetDocument.Open(source, false);
        using var recalculated = SpreadsheetDocument.Open(output, false);
        var expected = ReadModArraysOracleCells(native, "MOD probes").Values
            .Where(cell => cell.CellFormula?.Text.StartsWith("MOD(", StringComparison.Ordinal) == true).ToArray();
        Assert.Equal(caseCount, expected.Length);
        var actual = ReadModArraysOracleCells(recalculated, "MOD probes");
        foreach (Cell oracle in expected) {
            string address = oracle.CellReference!.Value!;
            Assert.True(actual.TryGetValue(address, out Cell? result), $"Missing recalculated MOD result at {address}.");
            Assert.Equal(oracle.CellFormula!.Text, result!.CellFormula!.Text);
            AssertModArraysCache(oracle, result, $"MOD probes!{address} ({workload})");
        }
    }

    private static void AssertModArraysCache(Cell expected, Cell actual, string location) {
        CellValues kind = expected.DataType?.Value ?? CellValues.Number;
        Assert.True(kind == (actual.DataType?.Value ?? CellValues.Number), $"Wrong cache type for {location}.");
        Assert.True(actual.CellValue != null, $"Missing cache for {location}.");
        string oracle = expected.CellValue!.Text;
        string result = actual.CellValue!.Text;
        if (kind == CellValues.Number) {
            double before = double.Parse(oracle, CultureInfo.InvariantCulture);
            double after = double.Parse(result, CultureInfo.InvariantCulture);
            Assert.True(Math.Abs(after - before) <= Math.Abs(before) * 4e-15, $"{location} yielded {result}, expected {oracle}.");
            return;
        }
        Assert.True(oracle == result, $"{location} yielded {result}, expected {oracle}.");
    }

    private static Dictionary<string, Cell> ReadModArraysOracleCells(SpreadsheetDocument document, string sheetName) {
        var workbook = document.WorkbookPart!;
        var sheet = workbook.Workbook!.Sheets!.Elements<Sheet>().Single(candidate => candidate.Name!.Value == sheetName);
        return ((WorksheetPart)workbook.GetPartById(sheet.Id!)).Worksheet!.GetFirstChild<SheetData>()!.Descendants<Cell>()
            .ToDictionary(cell => cell.CellReference!.Value!);
    }

    private static string NormalizeModArraysOracleRange(string value, string anchor) =>
        value.Equals(anchor + ":" + anchor, StringComparison.OrdinalIgnoreCase) ? anchor : value;
}
