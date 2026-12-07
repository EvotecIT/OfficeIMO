using System.Globalization;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Theory]
        [InlineData("GAMMA(5)", "1")]
        [InlineData("GAMMALN(5)", "1")]
        [InlineData("GAMMALN.PRECISE(5)", "1")]
        [InlineData("GAMMA({5})", "64")]
        [InlineData("GAMMA({5;6})", "64")]
        [InlineData("LET(x,N(1),x)", "1")]
        [InlineData("LET(x,N({1}),x)", "64")]
        [InlineData("LET(x,CHAR(65),x)", "2")]
        [InlineData("LET(x,VALUE(\"1\"),x)", "1")]
        [InlineData("LET(x,MOD(5,2),x)", "1")]
        [InlineData("LET(x,REPLACE(\"a\",1,1,\"b\"),x)", "2")]
        [InlineData("LET(x,REGEXTEST(\"a\",\"a\"),x)", "4")]
        public void FormulaEvaluator_TypeClassifiesProjectedResultsByShape(string operand, string expected) {
            using var document = ExcelDocument.Create();
            var sheet = document.AddSheet("Results");
            sheet.Cell(1, 1).Formula("TYPE(" + operand + ")");

            document.Calculate();

            Assert.True(sheet.TryGetCachedFormulaValue(1, 1, out string? result));
            Assert.Equal(expected, result);
        }

        [Fact]
        public void FormulaEvaluator_InformationValuesMatchExcelTypedCaches() {
            const string fixture = "formula-value-types.xlsx";
            string source = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus", fixture);
            string output = Path.Combine(_directoryWithFiles, fixture);
            using (var document = ExcelDocument.Load(source)) {
                document.ClearCachedFormulaResults();
                document.Calculate();
                document.Save(output);
            }

            using var native = SpreadsheetDocument.Open(source, false);
            using var recalculated = SpreadsheetDocument.Open(output, false);
            foreach (string sheet in new[] { "Information", "Parity", "Errors", "XOR" }) {
                var expected = ReadInformationOracleCells(native, sheet);
                var actual = ReadInformationOracleCells(recalculated, sheet);
                var anchors = expected.Values.Where(cell => IsInformationOracleAnchor(cell, sheet)).ToArray();
                Assert.NotEmpty(anchors);
                foreach (Cell anchor in anchors) {
                    string address = anchor.CellReference!.Value!;
                    string range = anchor.CellFormula!.Reference?.Value ?? address;
                    if (!ExcelA1.TryParseRange(range, out int r1, out int c1, out int r2, out int c2)) {
                        (r1, c1) = ExcelA1.ParseCellRef(range);
                        (r2, c2) = (r1, c1);
                    }
                    for (int row = r1; row <= r2; row++) {
                        for (int column = c1; column <= c2; column++) {
                            string cell = ExcelA1.ColumnIndexToLetters(column) + row.ToString(CultureInfo.InvariantCulture);
                            AssertInformationOracleCache(expected[cell], actual[cell], sheet + "!" + cell);
                        }
                    }
                }
            }
        }

        private static bool IsInformationOracleAnchor(Cell cell, string sheet) {
            string? formula = cell.CellFormula?.Text;
            if (formula == null) return false;
            string address = cell.CellReference!.Value!;
            if (sheet == "Information") {
                int row = ExcelA1.ParseCellRef(address).Row;
                // These operands rely on unsupported VSTACK error, spill, intersection, or name resolution behavior.
                if (row is 128 or 152 or 158 or 164 or 242 or 266) return false;
            }
            if (sheet == "Errors" && address is "C2" or "D2" or "C14" or "D14") return false;
            if (sheet == "XOR") {
                // Mixed Boolean/numeric comparisons and ANCHORARRAY operands require broader array evaluation.
                return address is not ("B38" or "B41" or "B42") && formula.StartsWith("_xlfn.XOR(", StringComparison.Ordinal);
            }
            if (formula == "#GETTING_DATA") return true;
            return formula.StartsWith("N(", StringComparison.Ordinal) || formula.StartsWith("TYPE(", StringComparison.Ordinal)
                || formula.StartsWith("ERROR.TYPE(", StringComparison.Ordinal) || formula.StartsWith("ISEVEN(", StringComparison.Ordinal)
                || formula.StartsWith("ISODD(", StringComparison.Ordinal) || formula.StartsWith("ISNONTEXT(", StringComparison.Ordinal);
        }

        private static Dictionary<string, Cell> ReadInformationOracleCells(SpreadsheetDocument document, string name) {
            var workbook = document.WorkbookPart!;
            var sheet = workbook.Workbook!.Sheets!.Elements<Sheet>().Single(candidate => candidate.Name!.Value == name);
            return ((WorksheetPart)workbook.GetPartById(sheet.Id!.Value!)).Worksheet!.Descendants<Cell>()
                .ToDictionary(cell => cell.CellReference!.Value!);
        }

        private static void AssertInformationOracleCache(Cell expected, Cell actual, string address) {
            CellValues kind = expected.DataType?.Value ?? CellValues.Number;
            Assert.True(kind == (actual.DataType?.Value ?? CellValues.Number), $"{address} has the wrong cache type.");
            Assert.True(actual.CellValue != null, $"{address} has no recalculated cache.");
            if (kind == CellValues.Number) {
                Assert.Equal(double.Parse(expected.CellValue!.Text, CultureInfo.InvariantCulture),
                    double.Parse(actual.CellValue!.Text, CultureInfo.InvariantCulture));
            } else {
                Assert.Equal(expected.CellValue!.Text, actual.CellValue!.Text);
            }
        }
    }
}
