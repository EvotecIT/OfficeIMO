using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Excel {
    [Fact]
    public void FormulaEvaluator_LetMatchesExcelScalarAndSpillCaches() {
        string source = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus", "lexical-values.xlsx");
        string output = Path.Combine(_directoryWithFiles, "LetValues.xlsx");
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
        foreach (string address in Enumerable.Range(1, 18).Where(row => row != 5).Select(row => $"E{row}").Append("F18")) {
            Cell expected = expectedCells[address];
            Cell actual = actualCells[address];
            Assert.NotNull(expected.CellValue);
            Assert.Equal(expected.CellValue!.Text, actual.CellValue?.Text);
            Assert.Equal(expected.DataType?.Value ?? CellValues.Number, actual.DataType?.Value ?? CellValues.Number);
            Assert.Equal(expected.CellFormula?.Reference?.Value, actual.CellFormula?.Reference?.Value);
        }
    }

    [Fact]
    public void FormulaEvaluator_LetKeepsDependencyCellsOutsideItsScope() {
        using var document = ExcelDocument.Create();
        var sheet = document.AddSheet("Sheet");
        document.SetNamedFormula("price", "7", save: false);
        sheet.Cell(1, 1).Formula("LET(price,2,B1+price)");
        sheet.Cell(1, 2).Formula("price");

        Assert.Equal(2, document.Calculate());
        Assert.True(sheet.TryGetCachedFormulaValue(1, 1, out string? result));
        Assert.Equal("9", result);
        Assert.Contains("_xlfn.LET(_xlpm.price,2,B1+_xlpm.price)",
            sheet.GetFormulaCells().Select(cell => cell.Formula));
    }
}
