using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;
public partial class Excel {
    [Fact]
    public void FormulaEvaluator_SheetInformationMatchesDesktopExcelCaches() {
        string fixtures = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus");
        string source = Path.Combine(fixtures, "sheet-introspection-native.xlsx");
        string output = Path.Combine(_directoryWithFiles, "SheetInformation.xlsx");
        using (var workbook = ExcelDocument.Load(source)) {
            workbook.ClearCachedFormulaResults();
            workbook.Calculate();
            workbook.Save(output);
        }

        using var native = SpreadsheetDocument.Open(source, false);
        using var recalculated = SpreadsheetDocument.Open(output, false);
        string[][] cases = File.ReadAllLines(Path.Combine(fixtures, "sheet-introspection-cases.tsv"))
            .Select(line => line.Split('\t')).ToArray();
        Assert.Equal(90, cases.Length);
        foreach (var group in cases.GroupBy(fields => fields[0])) {
            var expected = ReadSheetInformationCells(native, group.Key);
            var actual = ReadSheetInformationCells(recalculated, group.Key);
            foreach (string[] fields in group) {
                string address = fields[1];
                string location = $"{group.Key}!{address} ({fields[2]})";
                Cell oracle = expected[address];
                Assert.True(actual.TryGetValue(address, out Cell? result), $"Missing recalculated cell for {location}.");
                Assert.Equal(oracle.CellFormula!.Text, result!.CellFormula!.Text);
                CellValues kind = oracle.DataType?.Value ?? CellValues.Number;
                Assert.True(kind == (result.DataType?.Value ?? CellValues.Number), $"Wrong cache type for {location}.");
                Assert.True(result.CellValue?.Text == oracle.CellValue!.Text, $"{location} yielded {result.CellValue?.Text}, expected {oracle.CellValue!.Text}.");
            }
        }
    }

    private static Dictionary<string, Cell> ReadSheetInformationCells(SpreadsheetDocument document, string sheetName) {
        var workbook = document.WorkbookPart!;
        var sheet = workbook.Workbook!.Sheets!.Elements<Sheet>().Single(candidate => candidate.Name!.Value == sheetName);
        return ((WorksheetPart)workbook.GetPartById(sheet.Id!)).Worksheet!.GetFirstChild<SheetData>()!.Descendants<Cell>()
            .ToDictionary(cell => cell.CellReference!.Value!);
    }
}
