using System.Globalization;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Excel {
    [Theory]
    [InlineData("common-functions.xlsx", 86)]
    [InlineData("financial-precision-and-errors.xlsx", 22)]
    public void FormulaEvaluator_CumulativeCashFlowsMatchExcelCaches(string fixture, int count) {
        string source = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus", fixture);
        string output = Path.Combine(_directoryWithFiles, fixture);

        using (var document = ExcelDocument.Load(source)) {
            document.ClearCachedFormulaResults();
            document.Calculate();
            document.Save(output);
        }

        using var native = SpreadsheetDocument.Open(source, false);
        using var recalculated = SpreadsheetDocument.Open(output, false);
        var expectedCells = ReadCashFlowCells(native, count);
        var actualCells = ReadCashFlowCells(recalculated, count).ToDictionary(cell => cell.CellReference!.Value!);
        Assert.Equal(count, expectedCells.Length);
        foreach (Cell expected in expectedCells) {
            string address = expected.CellReference!.Value!;
            Cell actual = actualCells[address];
            CellValues type = expected.DataType?.Value ?? CellValues.Number;
            Assert.Equal(type, actual.DataType?.Value ?? CellValues.Number);
            Assert.Equal(expected.CellFormula!.Text, actual.CellFormula!.Text);
            string? nativeCache = expected.CellValue?.Text;
            string? actualCache = actual.CellValue?.Text;
            if (type == CellValues.Number) {
                double nativeNumber = double.Parse(nativeCache!, CultureInfo.InvariantCulture);
                Assert.True(double.TryParse(actualCache, NumberStyles.Float, CultureInfo.InvariantCulture, out double actualNumber)
                    && Math.Abs(nativeNumber - actualNumber) <= 1e-12 * Math.Max(1, Math.Abs(nativeNumber)),
                    $"{address}: Excel={nativeCache}, OfficeIMO={actualCache}.");
            } else {
                Assert.Equal(nativeCache, actualCache);
            }
        }
    }

    private static Cell[] ReadCashFlowCells(SpreadsheetDocument workbook, int count) {
        return workbook.WorkbookPart!.WorksheetParts.Single().Worksheet!.Descendants<Cell>()
            .Where(cell => cell.CellFormula != null && cell.CellReference!.Value!.StartsWith("B", StringComparison.Ordinal)
                && cell.CellReference.Value.Length > 1 && char.IsDigit(cell.CellReference.Value[1])
                && uint.Parse(cell.CellReference.Value.Substring(1), CultureInfo.InvariantCulture) <= count)
            .ToArray();
    }
}
