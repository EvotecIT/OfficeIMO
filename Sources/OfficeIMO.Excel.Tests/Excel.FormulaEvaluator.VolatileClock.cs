using System.Globalization;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Theory]
        [InlineData("1900-pass1")]
        [InlineData("1900-pass2")]
        [InlineData("1904-pass1")]
        [InlineData("1904-pass2")]
        public void FormulaEvaluator_VolatileClockMatchesExcelPassInvariants(string snapshot) {
            string file = $"volatile-excel-{snapshot}.xlsx";
            string source = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus", file);
            string output = Path.Combine(_directoryWithFiles, file);
            DateTime before = DateTime.Now;
            using (var document = ExcelDocument.Load(source)) {
                Assert.Equal(11, document.Calculate());
                document.Save(output);
            }
            DateTime after = DateTime.Now;

            using var native = SpreadsheetDocument.Open(source, false);
            using var recalculated = SpreadsheetDocument.Open(output, false);
            var expected = ReadVolatileClockCells(native);
            var actual = ReadVolatileClockCells(recalculated);
            Assert.Equal(11, expected.Count);
            Assert.Equal(expected.Count, actual.Count);

            var nativeTimes = new List<double>();
            var currentTimes = new List<double>();
            var nativeDates = new List<double>();
            var currentDates = new List<double>();
            foreach (var item in expected) {
                Cell recalculatedCell = actual[item.Key];
                Assert.Equal(CellValues.Number, recalculatedCell.DataType?.Value ?? CellValues.Number);
                string formula = item.Value.CellFormula!.Text;
                Assert.Equal(formula, recalculatedCell.CellFormula!.Text);
                double original = double.Parse(item.Value.CellValue!.Text, CultureInfo.InvariantCulture);
                double current = double.Parse(recalculatedCell.CellValue!.Text, CultureInfo.InvariantCulture);
                if (formula == "NOW()") {
                    nativeTimes.Add(original);
                    currentTimes.Add(current);
                } else if (formula == "TODAY()") {
                    nativeDates.Add(original);
                    currentDates.Add(current);
                } else {
                    Assert.Equal(original, current);
                }
            }

            Assert.Equal(3, nativeTimes.Count);
            Assert.Single(nativeTimes.Distinct());
            Assert.Single(currentTimes.Distinct());
            Assert.NotEmpty(nativeDates);
            Assert.All(nativeDates, day => Assert.Equal(Math.Floor(nativeTimes[0]), day));
            Assert.All(currentDates, day => Assert.Equal(Math.Floor(currentTimes[0]), day));
            double epochOffset = snapshot.StartsWith("1904", StringComparison.Ordinal) ? 1462 : 0;
            Assert.InRange(currentTimes[0], before.ToOADate() - epochOffset, after.ToOADate() - epochOffset);
        }

        private static Dictionary<string, Cell> ReadVolatileClockCells(SpreadsheetDocument document) {
            var workbook = document.WorkbookPart!;
            var cells = new Dictionary<string, Cell>(StringComparer.Ordinal);
            foreach (Sheet sheet in workbook.Workbook!.Sheets!.Elements<Sheet>()) {
                var part = (WorksheetPart)workbook.GetPartById(sheet.Id!.Value!);
                foreach (Cell cell in part.Worksheet!.Descendants<Cell>().Where(cell => cell.CellFormula != null)) {
                    cells.Add($"{sheet.Name}!{cell.CellReference}", cell);
                }
            }
            return cells;
        }
    }
}
