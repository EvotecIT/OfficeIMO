using System.Globalization;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;
public partial class Excel {
    [Theory]
    [InlineData(1900, 1262)]
    [InlineData(1904, 1263)]
    public void FormulaEvaluator_CouponDayCountsMatchDesktopExcelCaches(int epoch, int caseCount) {
        string fixtures = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus");
        string source = Path.Combine(fixtures, $"bond-coupon-{epoch}.xlsx");
        string output = Path.Combine(_directoryWithFiles, $"CouponDayCounts_{epoch}.xlsx");
        using (var workbook = ExcelDocument.Load(source)) {
            workbook.ClearCachedFormulaResults();
            workbook.Calculate();
            workbook.Save(output);
        }

        using var native = SpreadsheetDocument.Open(source, false);
        using var recalculated = SpreadsheetDocument.Open(output, false);
        var expected = ReadCouponOracleCells(native, "Coupons");
        var actual = ReadCouponOracleCells(recalculated, "Coupons");
        string[][] cases = File.ReadAllLines(Path.Combine(fixtures, "bond-coupon-day-counts.tsv"))
            .Select(line => line.Split('\t')).Where(fields => fields[0] == epoch.ToString(CultureInfo.InvariantCulture)).ToArray();
        Assert.Equal(caseCount, cases.Length);
        foreach (string[] fields in cases) {
            string address = fields[1];
            AssertCouponDayCount(expected[address], actual, $"Coupons!{address} ({fields[2]}, {epoch})");
        }
    }

    [Theory]
    [InlineData(1900)]
    [InlineData(1904)]
    public void FormulaEvaluator_CouponDayCountBoundariesMatchDesktopExcelCaches(int epoch) {
        string fixtures = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus");
        string source = Path.Combine(fixtures, $"coupon-day-count-boundaries-{epoch}.xlsx");
        string output = Path.Combine(_directoryWithFiles, $"CouponDayCountBoundaries_{epoch}.xlsx");
        using (var workbook = ExcelDocument.Load(source)) {
            workbook.ClearCachedFormulaResults();
            workbook.Calculate();
            workbook.Save(output);
        }

        using var native = SpreadsheetDocument.Open(source, false);
        using var recalculated = SpreadsheetDocument.Open(output, false);
        const string sheet = "Basis 1";
        var expected = ReadCouponOracleCells(native, sheet).Values
            .Where(cell => cell.CellFormula is { Text: string formula }
                && (formula.StartsWith("COUPDAYBS(", StringComparison.Ordinal) || formula.StartsWith("COUPDAYSNC(", StringComparison.Ordinal)))
            .ToArray();
        Assert.Equal(8242, expected.Length);
        var actual = ReadCouponOracleCells(recalculated, sheet);
        foreach (Cell oracle in expected)
            AssertCouponDayCount(oracle, actual, $"{sheet}!{oracle.CellReference!.Value} ({epoch})");
    }

    private static void AssertCouponDayCount(Cell oracle, Dictionary<string, Cell> actual, string location) {
        Assert.True(actual.TryGetValue(oracle.CellReference!.Value!, out Cell? result), $"Missing recalculated coupon result at {location}.");
        Assert.Equal(oracle.CellFormula!.Text, result!.CellFormula!.Text);
        AssertCouponCache(oracle, result, location);
    }
}
