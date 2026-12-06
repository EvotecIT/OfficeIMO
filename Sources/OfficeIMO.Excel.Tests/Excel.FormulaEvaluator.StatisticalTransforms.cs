using System.Globalization;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void FormulaEvaluator_StatisticalTransformsMatchExcelTypedCaches() {
            const string fixture = "stat-transforms.xlsx";
            string source = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus", fixture);
            string output = Path.Combine(_directoryWithFiles, fixture);
            using (var document = ExcelDocument.Load(source)) {
                document.ClearCachedFormulaResults();
                Assert.True(document.Calculate() >= 272);
                document.Save(output);
            }

            static Dictionary<string, Cell> GetResults(SpreadsheetDocument workbook) =>
                workbook.WorkbookPart!.WorksheetParts.Single().Worksheet!.Descendants<Cell>()
                    .Where(cell => cell.CellReference!.Value!.StartsWith("B", StringComparison.Ordinal) && cell.CellFormula != null)
                    .ToDictionary(cell => cell.CellReference!.Value!);

            using var native = SpreadsheetDocument.Open(source, false);
            using var recalculated = SpreadsheetDocument.Open(output, false);
            var expected = GetResults(native);
            var actual = GetResults(recalculated);
            Assert.Equal(272, expected.Count);
            foreach (var item in expected) {
                Cell saved = actual[item.Key];
                CellValues kind = item.Value.DataType?.Value ?? CellValues.Number;
                Assert.True(kind == (saved.DataType?.Value ?? CellValues.Number), $"{item.Key} has the wrong cache type.");
                string excelValue = item.Value.CellValue!.Text;
                string calculatedValue = saved.CellValue!.Text;
                if (kind == CellValues.Number) {
                    double excelNumber = double.Parse(excelValue, CultureInfo.InvariantCulture);
                    double calculatedNumber = double.Parse(calculatedValue, CultureInfo.InvariantCulture);
                    Assert.True(Math.Abs(excelNumber - calculatedNumber) <= Math.Abs(excelNumber) * 4e-15,
                        $"{item.Key}: Excel={excelValue}, OfficeIMO={calculatedValue}.");
                } else {
                    Assert.Equal(excelValue, calculatedValue);
                }
            }
        }
    }
}
