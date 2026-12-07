using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;
public partial class Excel {
    [Theory]
    [InlineData(1900)]
    [InlineData(1904)]
    public void FormulaEvaluator_SecurityDiscountMatchesDesktopExcelCaches(int epoch) {
        string fixtures = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus");
        string source = Path.Combine(fixtures, $"treasury-discount-{epoch}.xlsx");
        string output = Path.Combine(_directoryWithFiles, $"SecurityDiscount_{epoch}.xlsx");
        using (var workbook = ExcelDocument.Load(source)) {
            workbook.ClearCachedFormulaResults();
            workbook.Calculate();
            workbook.Save(output);
        }

        using var native = SpreadsheetDocument.Open(source, false);
        using var recalculated = SpreadsheetDocument.Open(output, false);
        CompareSecurityDiscountSheet(native, recalculated, "Discount", 573, epoch);
    }

    [Theory]
    [InlineData(1900)]
    [InlineData(1904)]
    public void FormulaEvaluator_SecurityDiscountCalendarBoundariesMatchExcelCaches(int epoch) {
        string fixtures = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus");
        string source = Path.Combine(fixtures, $"security-discount-boundaries-{epoch}.xlsx");
        string output = Path.Combine(_directoryWithFiles, $"SecurityDiscountBoundaries_{epoch}.xlsx");
        using (var workbook = ExcelDocument.Load(source)) {
            workbook.ClearCachedFormulaResults();
            workbook.Calculate();
            workbook.Save(output);
        }

        using var native = SpreadsheetDocument.Open(source, false);
        using var recalculated = SpreadsheetDocument.Open(output, false);
        CompareSecurityDiscountSheet(native, recalculated, "Calendar", 200, epoch);
        CompareSecurityDiscountSheet(native, recalculated, "Scan", 884, epoch);
        CompareSecurityDiscountSheet(native, recalculated, "Limits", 92, epoch);
        CompareSecurityDiscountSheet(native, recalculated, "DateText", 585, epoch);
    }

    private static void CompareSecurityDiscountSheet(SpreadsheetDocument native, SpreadsheetDocument recalculated,
        string sheetName, int count, int epoch) {
        var expected = ReadSecurityOracleCells(native, sheetName).Values
            .Where(cell => cell.CellFormula is { Text: string formula }
                && (formula.StartsWith("DISC(", StringComparison.Ordinal) || formula.StartsWith("INTRATE(", StringComparison.Ordinal)
                    || formula.StartsWith("RECEIVED(", StringComparison.Ordinal))).ToArray();
        Assert.Equal(count, expected.Length);
        var actual = ReadSecurityOracleCells(recalculated, sheetName);
        foreach (Cell oracle in expected) {
            string address = oracle.CellReference!.Value!;
            Assert.True(actual.TryGetValue(address, out Cell? result), $"Missing discount anchor at {sheetName}!{address}.");
            Assert.Equal(oracle.CellFormula!.Text, result!.CellFormula!.Text);
            AssertSecurityCache(oracle, result, $"{sheetName}!{address} ({epoch})");
        }
    }
}
