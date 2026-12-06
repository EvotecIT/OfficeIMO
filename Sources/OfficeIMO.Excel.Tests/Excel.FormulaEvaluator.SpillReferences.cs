using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void FormulaEvaluator_SpillReferencesFollowNativeExcelAcrossResizes() {
            using var document = ExcelDocument.Create();
            var dependents = document.AddSheet("Spill Dependents");
            var source = document.AddSheet("Spill Source");
            source.Cell(1, 2).Value(42);
            source.Cell(2, 6).Value(9);
            source.SetDynamicArrayFormula("A1", "SEQUENCE(D1)");
            source.SetDynamicArrayFormula("F1", "SEQUENCE(3)");
            source.SetDynamicArrayFormula("H1", "SEQUENCE(1)");
            source.Cell(1, 11).Formula("SUM(A1#)");
            source.Cell(2, 11).Formula("ROWS(A1#)");
            source.Cell(3, 11).Formula("INDEX(A1#,2)");
            source.Cell(4, 11).Formula("SUM(A2#)");
            source.Cell(5, 11).Formula("SUM(B1#)");
            source.Cell(6, 11).Formula("SUM(F1#)");
            source.Cell(7, 11).Formula("SUM(H1#)");
            source.SetDynamicArrayFormula("K9", "A1#");
            source.SetDynamicArrayFormula("D6", "SEQUENCE('Spill Dependents'!A1)");
            source.SetDynamicArrayFormula("K13", "IFERROR(F1#,-1)");
            source.SetDynamicArrayFormula("M1", "SEQUENCE(D1,1,0,1)");
            source.SetDynamicArrayFormula("N1", "FILTER(A1#,A1#>M1#)");
            dependents.Cell(1, 1).Formula("SUM('Spill Source'!$A$1#)");
            dependents.Cell(2, 1).Formula("ROWS('Spill Source'!$A$1#)");
            dependents.Cell(3, 1).Formula("IFERROR(SUM('Spill Source'!F1#),-1)");
            dependents.SetDynamicArrayFormula("C1", "'Spill Source'!A1#");
            dependents.Cell(1, 5).Formula("SUM(C1#)");

            foreach (int rows in new[] { 4, 1, 4 }) {
                source.Cell(1, 4).Value(rows);
                int calculated = document.Calculate();
                if (calculated != 20) {
                    var cells = document.Sheets.SelectMany(sheet => sheet.GetFormulaCells())
                        .Select(cell => $"{cell.SheetName}!{cell.CellReference}: {cell.CachedValue} {cell.IsSupportedByOfficeIMO}");
                    Assert.Fail($"Calculated {calculated} formulas. {string.Join(" | ", cells)}");
                }
                string output = Path.Combine(_directoryWithFiles, $"SpillReferences{rows}.xlsx");
                document.Save(output);
                string expected = Path.Combine(AppDomain.CurrentDomain.BaseDirectory,
                    "Documents", "ExcelFormulaCorpus", $"spill-references-{rows}.xlsx");
                AssertSpillReferenceSubsetMatchesExcel(expected, output);
                var shape = dependents.GetFormulaCells().Single(cell => cell.CellReference == "A2");
                Assert.Contains(shape.Dependencies, dependency => dependency.IndexOf("Spill Source", StringComparison.Ordinal) >= 0
                    && dependency.Replace("$", string.Empty).EndsWith("!A1", StringComparison.Ordinal));
            }

            source.Cell(1, 4).Value(1);
            Assert.Equal(20, document.Calculate());
            source.DeleteRows(1);
            document.Calculate();
            Assert.True(dependents.TryGetCachedFormulaValue(1, 1, out string? deletedReference));
            string deleted = Path.Combine(AppDomain.CurrentDomain.BaseDirectory,
                "Documents", "ExcelFormulaCorpus", "spill-references-deleted.xlsx");
            using var deletedOracle = ExcelDocumentReader.Open(deleted);
            Assert.Equal(deletedOracle.GetSheet("Spill Dependents").ReadRange("A1:A1")[0, 0], deletedReference);
        }

        [Fact]
        public void FormulaEvaluator_RecalculatesImportedDeletedSpillReference() {
            const string fixture = "spill-references-deleted.xlsx";
            string path = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus", fixture);
            using var expected = ExcelDocumentReader.Open(path);
            using var document = ExcelDocument.Load(path);
            document.ClearCachedFormulaResults();
            document.Calculate();

            string output = Path.Combine(_directoryWithFiles, fixture);
            document.Save(output);
            using var actual = ExcelDocumentReader.Open(output);
            Assert.Equal(expected.GetSheet("Spill Dependents").ReadRange("A1:A1")[0, 0],
                actual.GetSheet("Spill Dependents").ReadRange("A1:A1")[0, 0]);
        }

        [Fact]
        public void FormulaEvaluator_SpillWithBlankInputRetainsNestedShapeDependency() {
            string path = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus", "cross-sheet-spill-dependents.xlsx");
            using var expected = ExcelDocumentReader.Open(path);
            using var document = ExcelDocument.Create();
            var dependents = document.AddSheet("Spill Dependents");
            var source = document.AddSheet("Spill Source");
            source.SetDynamicArrayFormula("A1", "SEQUENCE(2,1,D1+1)");
            dependents.Cell(1, 1).Formula("SUM('Spill Source'!A1#)");
            dependents.Cell(2, 1).Formula("ROWS(INDEX('Spill Source'!A1#,0,1))");

            Assert.Equal(3, document.Calculate());
            string output = Path.Combine(_directoryWithFiles, "SpillWithBlankInput.xlsx");
            document.Save(output);
            using var actual = ExcelDocumentReader.Open(output);
            foreach (string sheetName in new[] { "Spill Dependents", "Spill Source" }) {
                Assert.Equal(expected.GetSheet(sheetName).ReadRange("A1:A2").Cast<object?>().ToArray(),
                    actual.GetSheet(sheetName).ReadRange("A1:A2").Cast<object?>().ToArray());
            }
            var shape = dependents.GetFormulaCells().Single(cell => cell.CellReference == "A2");
            Assert.Contains(shape.Dependencies, dependency => dependency.IndexOf("Spill Source", StringComparison.Ordinal) >= 0
                && dependency.Replace("$", string.Empty).EndsWith("!A1", StringComparison.Ordinal));
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void FormulaEvaluator_SpillReferencesWaitForAnActivePrecedent(bool imported) {
            string path = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus", "spill-order.xlsx");
            string output = Path.Combine(_directoryWithFiles, $"SpillOrder-{imported}.xlsx");
            using (var document = imported ? ExcelDocument.Load(path) : ExcelDocument.Create()) {
                if (imported) {
                    document.ClearCachedFormulaResults();
                } else {
                    var dependents = document.AddSheet("Dependents");
                    var source = document.AddSheet("Source");
                    source.SetDynamicArrayFormula("A1", "SEQUENCE(2,1,B2+10)");
                    source.SetDynamicArrayFormula("B1", "SEQUENCE(2,1,D1+1)");
                    dependents.Cell(1, 1).Formula("SUM(_xlfn.ANCHORARRAY (Source!B1))");
                }

                Assert.Equal(3, document.Calculate());
                document.Save(output);
            }

            using var expected = ExcelDocumentReader.Open(path);
            using var actual = ExcelDocumentReader.Open(output);
            Assert.Equal(expected.GetSheet("Source").ReadRange("A1:B2").Cast<object?>().ToArray(),
                actual.GetSheet("Source").ReadRange("A1:B2").Cast<object?>().ToArray());
            Assert.Equal(expected.GetSheet("Dependents").ReadRange("A1:A1")[0, 0],
                actual.GetSheet("Dependents").ReadRange("A1:A1")[0, 0]);
        }

        [Theory]
        [InlineData("spill-explicit-dependency-blank.xlsx", false)]
        [InlineData("spill-explicit-dependency-child.xlsx", true)]
        public void FormulaEvaluator_SpillPrecedentDistinguishesBlanksAndSpillChildren(string fixture, bool thirdOwner) {
            string path = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus", fixture);
            string output = Path.Combine(_directoryWithFiles, fixture);
            using (var document = ExcelDocument.Create()) {
                var dependents = document.AddSheet("Dependents");
                var source = document.AddSheet("Source");
                source.SetDynamicArrayFormula("A1", "SEQUENCE(2,1,SUM(B1#)+10)");
                source.SetDynamicArrayFormula("B1", "SEQUENCE(2,1,D1+1)");
                if (thirdOwner) source.SetDynamicArrayFormula("C1", "SEQUENCE(1,2,20)");
                dependents.Cell(1, 1).Formula("SUM(Source!A1#)");

                Assert.Equal(thirdOwner ? 4 : 3, document.Calculate());
                document.Save(output);
            }

            using var native = ExcelDocumentReader.Open(path);
            using var recalculated = ExcelDocumentReader.Open(output);
            Assert.Equal(native.GetSheet("Source").ReadRange("A1:D2").Cast<object?>().ToArray(),
                recalculated.GetSheet("Source").ReadRange("A1:D2").Cast<object?>().ToArray());
            Assert.Equal(native.GetSheet("Dependents").ReadRange("A1:A1")[0, 0],
                recalculated.GetSheet("Dependents").ReadRange("A1:A1")[0, 0]);
        }

        private static void AssertSpillReferenceSubsetMatchesExcel(string expected, string actual) {
            using var excelReader = ExcelDocumentReader.Open(expected);
            using var actualReader = ExcelDocumentReader.Open(actual);
            using var excelPackage = SpreadsheetDocument.Open(expected, false);
            using var actualPackage = SpreadsheetDocument.Open(actual, false);
            foreach (string sheetName in new[] { "Spill Source", "Spill Dependents" }) {
                var excelSheet = excelReader.GetSheet(sheetName);
                var actualSheet = actualReader.GetSheet(sheetName);
                var excelCells = SpillOracleFormulaCells(excelPackage, sheetName);
                var actualCells = SpillOracleFormulaCells(actualPackage, sheetName);
                foreach (var pair in excelCells) {
                    if (sheetName == "Spill Source" && pair.Key == "K8") continue;
                    Assert.True(actualCells.TryGetValue(pair.Key, out CellFormula? formula), $"Missing {sheetName}!{pair.Key}.");
                    Assert.Equal(pair.Value.Text, formula!.Text);
                    Assert.Equal(NormalizeOracleSpillRange(pair.Value.Reference?.Value), NormalizeOracleSpillRange(formula.Reference?.Value));
                }
                string[] ranges = sheetName == "Spill Source"
                    ? new[] { "A1:A4", "D6:D15", "F1:F4", "H1:H2", "K1:K7", "K9:K13", "M1:N4" }
                    : new[] { "A1:A3", "C1:C4", "E1:E1" };
                foreach (string range in ranges)
                    Assert.Equal(excelSheet.ReadRange(range).Cast<object?>().ToArray(),
                        actualSheet.ReadRange(range).Cast<object?>().ToArray());
            }
        }

        private static Dictionary<string, CellFormula> SpillOracleFormulaCells(SpreadsheetDocument document, string sheetName) {
            var workbook = document.WorkbookPart!;
            var sheet = workbook.Workbook!.Sheets!.Elements<Sheet>().Single(item => item.Name == sheetName);
            return ((WorksheetPart)workbook.GetPartById(sheet.Id!)).Worksheet!.Descendants<Cell>()
                .Where(cell => cell.CellFormula != null)
                .ToDictionary(cell => cell.CellReference!.Value!, cell => cell.CellFormula!);
        }

        private static string? NormalizeOracleSpillRange(string? range) {
            return range != null && range.IndexOf(':') < 0 ? range + ":" + range : range;
        }
    }
}
