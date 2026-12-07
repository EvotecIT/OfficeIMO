using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;
public partial class Excel {
    [Fact]
    public void FormulaEvaluator_LambdaOmissionMatchesDesktopExcelCaches() {
        string fixtures = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus");
        string source = Path.Combine(fixtures, "isomitted-lambda-native.xlsx");
        string output = Path.Combine(_directoryWithFiles, "LambdaOmissionRecalculated.xlsx");
        using (var workbook = ExcelDocument.Load(source)) {
            workbook.ClearCachedFormulaResults();
            workbook.Calculate();
            workbook.Save(output);
        }

        using var native = SpreadsheetDocument.Open(source, false);
        using var recalculated = SpreadsheetDocument.Open(output, false);
        string[] cases = File.ReadAllLines(Path.Combine(fixtures, "isomitted-lambda-cases.tsv"));
        foreach (var sheet in cases.Select(line => line.Split('\t')).GroupBy(fields => fields[0])) {
            var expected = ReadLambdaResultCells(native, sheet.Key).ToDictionary(cell => cell.CellReference!.Value!);
            var actual = ReadLambdaResultCells(recalculated, sheet.Key).ToDictionary(cell => cell.CellReference!.Value!);
            foreach (string address in sheet.Select(fields => fields[1])) {
                Cell oracle = expected[address];
                Assert.True(actual.TryGetValue(address, out Cell? result) && result.CellValue != null,
                    $"Missing recalculated cache at {sheet.Key}!{address}.");
                Assert.Equal(oracle.DataType?.Value ?? CellValues.Number, result!.DataType?.Value ?? CellValues.Number);
                Assert.True(oracle.CellValue!.Text == result.CellValue!.Text,
                    $"{sheet.Key}!{address} yielded {result.CellValue.Text}, expected {oracle.CellValue.Text}.");
                Assert.Equal(NormalizeLetSpillRange(oracle.CellFormula?.Reference?.Value),
                    NormalizeLetSpillRange(result.CellFormula?.Reference?.Value));
            }
        }
    }
}
