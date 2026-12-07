using System.Globalization;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;
public partial class Excel {
    [Theory]
    [InlineData(1900)]
    [InlineData(1904)]
    public void FormulaEvaluator_CouponDatesMatchDesktopExcelCaches(int epoch) {
        string fixtures = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus");
        string source = Path.Combine(fixtures, $"bond-coupon-{epoch}.xlsx");
        string output = Path.Combine(_directoryWithFiles, $"CouponDates_{epoch}.xlsx");
        using (var workbook = ExcelDocument.Load(source)) {
            workbook.ClearCachedFormulaResults();
            workbook.Calculate();
            workbook.Save(output);
        }

        using var native = SpreadsheetDocument.Open(source, false);
        using var recalculated = SpreadsheetDocument.Open(output, false);
        var nativeCells = ReadCouponOracleCells(native, "Coupons");
        // These inputs are formulas whose invalid VALUE text is outside this calculation change.
        int[] upstreamValueRows = nativeCells.Values
            .Where(cell => cell.CellFormula?.Text.StartsWith("VALUE(", StringComparison.Ordinal) == true)
            .Select(cell => ExcelA1.ParseCellRef(cell.CellReference!.Value!).Row).Distinct().ToArray();
        Assert.Equal(4, upstreamValueRows.Length);
        var expected = nativeCells.Values
            .Where(cell => cell.CellFormula is { Text: string formula }
                && (formula.StartsWith("COUPNCD(", StringComparison.Ordinal) || formula.StartsWith("COUPPCD(", StringComparison.Ordinal)
                    || formula.StartsWith("COUPNUM(", StringComparison.Ordinal))
                && !upstreamValueRows.Contains(ExcelA1.ParseCellRef(cell.CellReference!.Value!).Row)).ToArray();
        Assert.Equal(1356, expected.Length);
        var actual = ReadCouponOracleCells(recalculated, "Coupons");
        foreach (Cell oracle in expected) {
            string address = oracle.CellReference!.Value!;
            Assert.True(actual.TryGetValue(address, out Cell? result), $"Missing coupon anchor {address}.");
            Assert.Equal(oracle.CellFormula!.Text, result!.CellFormula!.Text);
            AssertCouponCache(oracle, result, $"Coupons!{address} ({epoch})");
        }
    }

    private static void AssertCouponCache(Cell expected, Cell actual, string location) {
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

    private static Dictionary<string, Cell> ReadCouponOracleCells(SpreadsheetDocument document, string sheetName) {
        var workbook = document.WorkbookPart!;
        var sheet = workbook.Workbook!.Sheets!.Elements<Sheet>().Single(candidate => candidate.Name!.Value == sheetName);
        return ((WorksheetPart)workbook.GetPartById(sheet.Id!.Value!)).Worksheet!.GetFirstChild<SheetData>()!.Descendants<Cell>()
            .ToDictionary(cell => cell.CellReference!.Value!);
    }
}
