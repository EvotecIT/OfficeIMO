using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Excel {
    [Fact]
    public void FormulaEvaluator_ReptErrorPrecedenceMatchesExcelSavedCaches() {
        const string fixture = "rept-error-precedence.xlsx";
        string source = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus", fixture);
        string output = Path.Combine(_directoryWithFiles, fixture);
        using (var document = ExcelDocument.Load(source)) {
            document.ClearCachedFormulaResults();
            Assert.Equal(9, document.Calculate());
            document.Save(output);
        }

        using var native = SpreadsheetDocument.Open(source, false);
        using var recalculated = SpreadsheetDocument.Open(output, false);
        var expected = native.WorkbookPart!.WorksheetParts.Single().Worksheet!.Descendants<Cell>()
            .Where(cell => cell.CellFormula != null).ToDictionary(cell => cell.CellReference!.Value!);
        var actual = recalculated.WorkbookPart!.WorksheetParts.Single().Worksheet!.Descendants<Cell>()
            .Where(cell => cell.CellFormula != null).ToDictionary(cell => cell.CellReference!.Value!);
        Assert.Equal(9, expected.Count);
        foreach (var item in expected) {
            Cell result = actual[item.Key];
            Assert.Equal(item.Value.DataType?.Value ?? CellValues.Number, result.DataType?.Value ?? CellValues.Number);
            Assert.NotNull(result.CellValue);
            Assert.Equal(item.Value.CellValue!.Text, result.CellValue!.Text);
        }
    }

    [Theory]
    [InlineData(1)]
    [InlineData(2)]
    public void FormulaEvaluator_TextPositionsMatchExcelCompatibilityVersion(int version) {
        string fixture = $"unicode-formulas-compat-v{version}.xlsx";
        string source = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus", fixture);
        string output = Path.Combine(_directoryWithFiles, fixture);
        using (var document = ExcelDocument.Load(source)) {
            document.ClearCachedFormulaResults();
            document.Calculate();
            document.Save(output);
        }

        using var native = SpreadsheetDocument.Open(source, false);
        using var recalculated = SpreadsheetDocument.Open(output, false);
        var expectedCells = native.WorkbookPart!.WorksheetParts.Single().Worksheet!.Descendants<Cell>()
            .ToDictionary(cell => cell.CellReference!.Value!);
        var actualCells = recalculated.WorkbookPart!.WorksheetParts.Single().Worksheet!.Descendants<Cell>()
            .ToDictionary(cell => cell.CellReference!.Value!);
        for (int row = 1; row <= 66; row++) {
            string address = "B" + row;
            var expected = expectedCells[address];
            Assert.True(actualCells.TryGetValue(address, out Cell? actual), $"Missing calculated cell {address}.");
            Assert.Equal(expected.DataType?.Value ?? CellValues.Number, actual!.DataType?.Value ?? CellValues.Number);
            Assert.True(expected.CellValue?.Text == actual.CellValue?.Text && actual.CellValue != null,
                $"{fixture}!{address}: Excel={expected.CellValue?.Text}, OfficeIMO={actual.CellValue?.Text}.");
            if (row == 65) Assert.Equal(expected.CellFormula!.Reference!.Value, actual.CellFormula!.Reference!.Value);
        }
    }

    [Theory]
    [InlineData(1)]
    [InlineData(2)]
    public void FormulaEvaluator_TextSearchAndLengthBoundariesMatchExcel(int version) {
        string fixture = $"unicode-review-v{version}.xlsx";
        string source = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus", fixture);
        string output = Path.Combine(_directoryWithFiles, fixture);
        using (var document = ExcelDocument.Load(source)) {
            document.ClearCachedFormulaResults();
            document.Calculate();
            document.Save(output);
        }

        using var native = SpreadsheetDocument.Open(source, false);
        using var recalculated = SpreadsheetDocument.Open(output, false);
        using var reopened = ExcelDocument.Load(output, new ExcelLoadOptions { AccessMode = OfficeDocumentAccessMode.ReadOnly });
        Assert.Equal(version == 2, reopened.ReadUnicodeFormulaTextPositionMode());
        var expectedCells = native.WorkbookPart!.WorksheetParts.Single().Worksheet!.Descendants<Cell>()
            .ToDictionary(cell => cell.CellReference!.Value!);
        var actualCells = recalculated.WorkbookPart!.WorksheetParts.Single().Worksheet!.Descendants<Cell>()
            .ToDictionary(cell => cell.CellReference!.Value!);
        for (int row = 2; row <= 112; row++) {
            string address = "B" + row;
            Cell expected = expectedCells[address];
            Assert.True(actualCells.TryGetValue(address, out Cell? actual) && actual.CellValue != null,
                $"Missing result at {fixture}!{address}.");
            Assert.Equal(expected.DataType?.Value ?? CellValues.Number, actual!.DataType?.Value ?? CellValues.Number);
            if (version == 1 && row is 3 or 4) {
                // Excel's saved escape is ambiguous at the underscore boundary. Compare the live Excel UTF-16
                // units recorded with the original fixture and require an unambiguous round trip.
                Assert.Equal("_x0041_xD83D_", expected.CellValue!.Text);
                Assert.True(reopened["Unicode"].TryGetCachedFormulaValue(row, 2, out string? semantic));
                Assert.Equal("_x0041\uD83D", semantic);
            } else {
                Assert.True(expected.CellValue!.Text == actual.CellValue!.Text,
                    $"{fixture}!{address} differs from the native cache.");
            }
        }
    }

    [Fact]
    public void FormulaEvaluator_TextPositionModeKeepsPlainLoadedWorkbooksDeferred() {
        string path = Path.Combine(_directoryWithFiles, "DeferredTextPosition.xlsx");
        using (var document = ExcelDocument.Create()) {
            var sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).Value("A😀");
            sheet.Cell(1, 2).Formula("LEN(A1)");
            document.Save(path);
        }

        using var loaded = ExcelDocument.Load(path);
        Assert.True(loaded.IsPackageDeferred);
        Assert.Equal(1, loaded.Calculate());
        Assert.True(loaded.IsPackageDeferred);
        Assert.True(loaded["Data"].TryGetCachedFormulaValue(1, 2, out string? result));
        Assert.Equal("3", result);
    }
}
