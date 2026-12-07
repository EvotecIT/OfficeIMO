using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;
public partial class Excel {
    [Fact]
    public void FormulaEvaluator_LegacyCharactersMatchWindowsDesktopExcelCaches() {
        string fixtures = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus");
        string source = Path.Combine(fixtures, "common-functions.xlsx");
        string output = Path.Combine(_directoryWithFiles, "LegacyCharacterFunctions.xlsx");
        using (var workbook = ExcelDocument.Load(source)) {
            workbook.ClearCachedFormulaResults();
            workbook.Calculate();
            workbook.Save(output);
        }

        using var native = SpreadsheetDocument.Open(source, false);
        using var recalculated = SpreadsheetDocument.Open(output, false);
        var expected = ReadLegacyCharacterOracleCells(native);
        var actual = ReadLegacyCharacterOracleCells(recalculated);
        var anchors = expected.Values.Where(cell => cell.CellFormula?.Text is string formula
            && (formula.StartsWith("CHAR(", StringComparison.Ordinal) || formula.StartsWith("CODE(", StringComparison.Ordinal))).ToArray();
        Assert.Equal(28, anchors.Length);
        foreach (Cell oracle in anchors) {
            string anchor = oracle.CellReference!.Value!;
            string range = oracle.CellFormula!.Reference?.Value ?? anchor;
            if (!ExcelA1.TryParseRange(range, out int r1, out int c1, out int r2, out int c2)) {
                (r1, c1) = ExcelA1.ParseCellRef(anchor);
                (r2, c2) = (r1, c1);
            }
            Assert.Equal(oracle.CellFormula.Reference?.Value, actual[anchor].CellFormula?.Reference?.Value);
            for (int row = r1; row <= r2; row++) {
                for (int column = c1; column <= c2; column++) {
                    string address = ExcelA1.CellReference(row, column);
                    Cell before = expected[address];
                    Cell after = actual[address];
                    CellValues kind = before.DataType?.Value ?? CellValues.Number;
                    Assert.True(kind == (after.DataType?.Value ?? CellValues.Number), $"{address} was saved with the wrong cache type.");
                    Assert.True(before.CellValue!.Text == after.CellValue?.Text,
                        $"{address} saved {after.CellValue?.Text ?? "(missing)"}, expected {before.CellValue.Text}.");
                }
            }
        }
    }

    private static Dictionary<string, Cell> ReadLegacyCharacterOracleCells(SpreadsheetDocument document) =>
        document.WorkbookPart!.WorksheetParts.Single().Worksheet!.GetFirstChild<SheetData>()!.Descendants<Cell>()
            .ToDictionary(cell => cell.CellReference!.Value!);
}
