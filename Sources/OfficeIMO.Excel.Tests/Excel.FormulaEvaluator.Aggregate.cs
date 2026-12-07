using System.Globalization;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Excel {
    [Theory]
    [InlineData("aggregate-typed-errors-native.xlsx", "Cases", 'B', 757, false)]
    [InlineData("aggregate-typed-errors-native.xlsx", "DirectArguments", 'B', 48, false)]
    [InlineData("exclusive-percentile-endpoints-native.xlsx", "Endpoints", 'F', 32, false)]
    [InlineData("exclusive-percentile-endpoints-native.xlsx", "Endpoints", 'E', 13, true)]
    [InlineData("aggregate-comparison-masks-native.xlsx", "MasksVisible", 'F', 16, false)]
    [InlineData("aggregate-comparison-masks-native.xlsx", "MasksHidden", 'F', 16, false)]
    [InlineData("aggregate-whole-rows-native.xlsx", "WholeRows", 'B', 13, false)]
    public void FormulaEvaluator_AggregateMatchesDesktopExcelCaches(string fixture, string sheet, char column, int expectedCount, bool numericOnly) {
        string source = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus", fixture);
        string output = Path.Combine(_directoryWithFiles, $"aggregate-{sheet}-{column}.xlsx");
        using (var workbook = ExcelDocument.Load(source)) {
            workbook.ClearCachedFormulaResults();
            workbook.Calculate();
            workbook.Save(output);
        }

        using var native = SpreadsheetDocument.Open(source, false);
        using var recalculated = SpreadsheetDocument.Open(output, false);
        var expected = ReadAggregateOracleCells(native, sheet);
        var actual = ReadAggregateOracleCells(recalculated, sheet).ToDictionary(cell => cell.CellReference!.Value!);
        int compared = 0;
        foreach (Cell oracle in expected) {
            string address = oracle.CellReference!.Value!;
            if (oracle.CellFormula is null || address.Length < 2 || address[0] != column || !char.IsDigit(address[1])) continue;
            CellValues kind = oracle.DataType?.Value ?? CellValues.Number;
            if (numericOnly && kind != CellValues.Number) continue;
            string location = $"{sheet}!{address} ({oracle.CellFormula.Text})";
            Assert.True(actual.TryGetValue(address, out Cell? result), $"Missing recalculated cell for {location}.");
            Assert.Equal(oracle.CellFormula.Text, result!.CellFormula!.Text);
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

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void FormulaEvaluator_AggregateRefreshesAfterRowVisibilityChanges(bool useOutline) {
        string fixtures = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus");
        using var workbook = ExcelDocument.Load(Path.Combine(fixtures, "aggregate-row-visible-native.xlsx"));
        var sheet = workbook.Sheets[0];
        workbook.Calculate();
        Assert.All(sheet.InspectFormulas().Formulas, formula => Assert.False(formula.IsDirty));
        AssertAggregateRowToggleCache("visible");

        if (useOutline) {
            sheet.GroupRows(2, 2, collapsed: true);
        } else {
            sheet.SetRowHidden(2, true);
        }
        Assert.Contains(sheet.InspectFormulas().Formulas, formula => formula.IsDirty);
        workbook.Calculate();
        AssertAggregateRowToggleCache("hidden");

        if (useOutline) {
            sheet.ClearRowGroup(2, 2);
        } else {
            sheet.SetRowHidden(2, false);
        }
        Assert.Contains(sheet.InspectFormulas().Formulas, formula => formula.IsDirty);
        workbook.Calculate();
        AssertAggregateRowToggleCache("restored");

        void AssertAggregateRowToggleCache(string visibility) {
            using var native = SpreadsheetDocument.Open(Path.Combine(fixtures, $"aggregate-row-{visibility}-native.xlsx"), false);
            var oracle = ReadAggregateOracleCells(native, "RowToggle").Where(cell => cell.CellFormula is not null).ToArray();
            Assert.Equal(3, oracle.Length);
            foreach (Cell expected in oracle) {
                string address = expected.CellReference!.Value!;
                int row = int.Parse(address.Substring(1), CultureInfo.InvariantCulture);
                Assert.True(sheet.TryGetCachedFormulaValue(row, 2, out string? actual), address);
                Assert.Equal(expected.CellValue!.Text, actual);
            }
        }
    }

    private static IEnumerable<Cell> ReadAggregateOracleCells(SpreadsheetDocument document, string sheetName) {
        var workbook = document.WorkbookPart!;
        var sheet = workbook.Workbook!.Sheets!.Elements<Sheet>().Single(candidate => candidate.Name!.Value == sheetName);
        return ((WorksheetPart)workbook.GetPartById(sheet.Id!)).Worksheet!.GetFirstChild<SheetData>()!.Descendants<Cell>();
    }
}
