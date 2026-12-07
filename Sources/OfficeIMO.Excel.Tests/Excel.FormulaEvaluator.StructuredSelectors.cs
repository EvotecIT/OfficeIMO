using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Theory]
        [InlineData("01-original", "B6 B21 B22 B23 B24 B25 B26 B27 B28 B29 B32 B40")]
        [InlineData("02-renamed-resized", "B2 B3 B4 B6 B21 B22 B23 B24 B25 B26 B27 B28 B29 B30 B32 B40 B41")]
        [InlineData("03-no-totals", "B2 B3 B6 B21 B22 B23 B24 B25 B26 B27 B28 B29 B40 B41")]
        [InlineData("04-hidden-headers", "B2 B3 B6 B21 B22 B23 B24 B25 B26 B27 B28 B29 B32 B40 B41")]
        public void FormulaEvaluator_StructuredSelectorsMatchExcelCache(string snapshot, string addresses) {
            string file = $"structured-{snapshot}.xlsx";
            string source = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus", file);
            string output = Path.Combine(_directoryWithFiles, file);
            using (var document = ExcelDocument.Load(source)) {
                document.ClearCachedFormulaResults();
                document.Calculate();
                document.Save(output);
            }

            using var native = SpreadsheetDocument.Open(source, false);
            using var recalculated = SpreadsheetDocument.Open(output, false);
            AssertStructuredSelectorCaches(native, recalculated, "Probes", addresses.Split(' '));
            AssertStructuredSelectorCaches(native, recalculated, "Table Data", new[] { "Q3", "Q5", "Q8", "Q10" });
        }

        private static void AssertStructuredSelectorCaches(SpreadsheetDocument native, SpreadsheetDocument recalculated,
            string sheetName, IReadOnlyList<string> addresses) {
            static Dictionary<string, Cell> GetCells(SpreadsheetDocument document, string name) {
                var workbook = document.WorkbookPart!;
                var sheet = workbook.Workbook!.Sheets!.Elements<Sheet>().Single(candidate => candidate.Name!.Value == name);
                return ((WorksheetPart)workbook.GetPartById(sheet.Id!.Value!)).Worksheet!.Descendants<Cell>()
                    .ToDictionary(cell => cell.CellReference!.Value!);
            }

            var expected = GetCells(native, sheetName);
            var actual = GetCells(recalculated, sheetName);
            foreach (string address in addresses) {
                var oracle = LookupOracleCache(native, expected[address]);
                var saved = LookupOracleCache(recalculated, actual[address]);
                Assert.True(oracle.Kind == saved.Kind && EquivalentFormulaCache(oracle.Value, saved.Value),
                    $"{sheetName}!{address}: Excel={oracle}, OfficeIMO={saved}.");
            }
        }
    }
}
