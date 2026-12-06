using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void FormulaEvaluator_ArraySelectionMatchesExcelSpillRangesAndTypedCaches() {
            string source = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus", "array-selection.xlsx");
            string output = Path.Combine(_directoryWithFiles, "ArraySelection.xlsx");

            using var native = SpreadsheetDocument.Open(source, false);
            var expectedCells = native.WorkbookPart!.WorksheetParts.Single().Worksheet!.Descendants<Cell>()
                .ToDictionary(cell => cell.CellReference!.Value!);
            var expectedAnchors = expectedCells.Where(pair => pair.Value.CellFormula?.Reference != null)
                .ToDictionary(pair => pair.Key, pair => pair.Value.CellFormula!);
            Assert.Equal(34, expectedAnchors.Count);

            using (var document = ExcelDocument.Create()) {
                var sheet = document.AddSheet("Selection");
                sheet.Cell(1, 1).Value(0.123456789012345);
                sheet.Cell(1, 2).Value("x");
                sheet.Cell(1, 3).Formula("TRUE()");
                sheet.Cell(2, 1).Value(4);
                sheet.Cell(2, 3).Formula("NA()");
                sheet.Cell(3, 1).Value(7);
                sheet.Cell(3, 2).Value(8);
                sheet.Cell(3, 3).Value(9);
                foreach (var anchor in expectedAnchors)
                    sheet.SetDynamicArrayFormula(anchor.Key, anchor.Value.Text.Replace("_xlfn.", string.Empty));

                Assert.Equal(expectedAnchors.Count + 2, document.Calculate());
                document.Save(output);
            }

            using var saved = SpreadsheetDocument.Open(output, false);
            var actualCells = saved.WorkbookPart!.WorksheetParts.Single().Worksheet!.Descendants<Cell>()
                .ToDictionary(cell => cell.CellReference!.Value!);
            var actualAnchors = actualCells.Where(pair => pair.Value.CellFormula?.Reference != null)
                .ToDictionary(pair => pair.Key, pair => pair.Value.CellFormula!);
            Assert.Equal(expectedAnchors.Count, actualAnchors.Count);

            using var expected = ExcelDocumentReader.Open(source);
            using var actual = ExcelDocumentReader.Open(output);
            var expectedSheet = expected.GetSheet("Selection");
            var actualSheet = actual.GetSheet("Selection");
            foreach (var anchor in expectedAnchors) {
                Assert.True(actualAnchors.TryGetValue(anchor.Key, out CellFormula? formula), $"Formula {anchor.Key} is missing.");
                Assert.Equal(anchor.Value.Text, formula!.Text);
                string range = anchor.Value.Reference!.Value!;
                string fullRange = range == anchor.Key ? $"{range}:{range}" : range;
                string? actualRange = formula.Reference?.Value;
                Assert.Equal(fullRange, actualRange == anchor.Key ? $"{actualRange}:{actualRange}" : actualRange);
                Assert.True(ExcelA1.TryParseRange(fullRange, out int firstRow, out int firstColumn, out _, out _));
                object?[,] expectedValues = expectedSheet.ReadRange(fullRange);
                object?[,] actualValues = actualSheet.ReadRange(fullRange);
                for (int row = 0; row < expectedValues.GetLength(0); row++) {
                    for (int column = 0; column < expectedValues.GetLength(1); column++) {
                        string reference = ExcelA1.CellReference(firstRow + row, firstColumn + column);
                        Assert.True(actualCells.TryGetValue(reference, out Cell? actualCell), $"Missing spill cell {reference}.");
                        bool expectedError = expectedCells[reference].DataType?.Value == CellValues.Error;
                        bool actualError = actualCell!.DataType?.Value == CellValues.Error;
                        Assert.True(expectedError == actualError, $"{reference}: the cached error type differs from Excel.");
                        object? expectedValue = expectedValues[row, column];
                        object? actualValue = actualValues[row, column];
                        Assert.True(Equals(expectedValue, actualValue),
                            $"{range} offset ({row}, {column}): Excel={expectedValue} ({expectedValue?.GetType().Name}), OfficeIMO={actualValue} ({actualValue?.GetType().Name}).");
                    }
                }
            }
        }

        [Fact]
        public void FormulaEvaluator_ArraySelectionPreservesExcelIndexOperandTypes() {
            string source = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus", "array-index-coercion.xlsx");
            string output = Path.Combine(_directoryWithFiles, "ArrayIndexCoercion.xlsx");
            File.Copy(source, output);
            using (var document = ExcelDocument.Load(output)) {
                Assert.Equal(18, document.Calculate());
                document.Save();
            }

            using var native = SpreadsheetDocument.Open(source, false);
            using var actual = SpreadsheetDocument.Open(output, false);
            var expected = native.WorkbookPart!.WorksheetParts.Single().Worksheet!.Descendants<Cell>()
                .Where(cell => cell.CellReference!.Value!.StartsWith("E", StringComparison.Ordinal) && cell.CellFormula != null);
            var actualCells = actual.WorkbookPart!.WorksheetParts.Single().Worksheet!.Descendants<Cell>()
                .ToDictionary(cell => cell.CellReference!.Value!);
            foreach (Cell cell in expected)
                Assert.Equal(LookupOracleCache(native, cell), LookupOracleCache(actual, actualCells[cell.CellReference!.Value!]));
        }

        [Fact]
        public void FormulaEvaluator_ArraySelectionMatchesExcelNamedVectorsAndErrorOrder() {
            string source = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus",
                "array-named-selection.xlsx");
            string output = Path.Combine(_directoryWithFiles, "ArrayNamedSelection.xlsx");
            using (var document = ExcelDocument.Load(source)) {
                document.ClearCachedFormulaResults();
                document.Calculate();
                document.Save(output);
            }

            using var native = SpreadsheetDocument.Open(source, false);
            using var actual = SpreadsheetDocument.Open(output, false);
            var expectedCells = native.WorkbookPart!.WorksheetParts.Single().Worksheet!.Descendants<Cell>()
                .ToDictionary(cell => cell.CellReference!.Value!);
            var actualCells = actual.WorkbookPart!.WorksheetParts.Single().Worksheet!.Descendants<Cell>()
                .ToDictionary(cell => cell.CellReference!.Value!);
            Assert.Equal("{2,1}", native.WorkbookPart!.Workbook!.DefinedNames!.Elements<DefinedName>()
                .Single(name => name.Name == "NumericIndices").Text);
            var anchors = expectedCells.Where(pair => pair.Value.CellFormula?.Text
                .StartsWith("_xlfn.CHOOSE", StringComparison.Ordinal) == true).ToArray();
            Assert.Equal(46, anchors.Length);
            foreach (var anchor in anchors) {
                string range = anchor.Value.CellFormula!.Reference!.Value!;
                if (!ExcelA1.TryParseRange(range, out int top, out int left, out int bottom, out int right)) {
                    (top, left) = ExcelA1.ParseCellRef(range);
                    (bottom, right) = (top, left);
                }
                string actualRange = actualCells[anchor.Key].CellFormula!.Reference!.Value!;
                Assert.Equal(top == bottom && left == right ? anchor.Key : range,
                    actualRange == anchor.Key + ":" + anchor.Key ? anchor.Key : actualRange);
                for (int row = top; row <= bottom; row++) {
                    for (int col = left; col <= right; col++) {
                        string address = ExcelA1.CellReference(row, col);
                        var expected = LookupOracleCache(native, expectedCells[address]);
                        var calculated = LookupOracleCache(actual, actualCells[address]);
                        Assert.True(expected == calculated, $"{address}: Excel={expected}, OfficeIMO={calculated}.");
                    }
                }
            }
        }

        [Fact]
        public void FormulaEvaluator_ArraySelectionDistinguishesScalarAndArrayComparisons() {
            const string sheetName = "Comparison Indices";
            string source = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus",
                "comparison-indices-and-underflow.xlsx");
            string output = Path.Combine(_directoryWithFiles, "ComparisonIndices.xlsx");
            using (var document = ExcelDocument.Load(source)) {
                document.ClearCachedFormulaResults();
                document.Calculate();
                document.Save(output);
            }

            using var expected = ExcelDocumentReader.Open(source);
            using var actual = ExcelDocumentReader.Open(output);
            foreach (string range in new[] { "E1:E3", "E5:E7", "G1:I1", "G5:I5", "E9:G9", "E13:G13" }) {
                Assert.Equal(expected.GetSheet(sheetName).ReadRange(range).Cast<object?>().ToArray(),
                    actual.GetSheet(sheetName).ReadRange(range).Cast<object?>().ToArray());
            }
        }

        [Theory]
        [InlineData("TAKE(NA(),UNKNOWN())")]
        [InlineData("DROP(NA(),1,UNKNOWN())")]
        [InlineData("CHOOSECOLS(NA(),UNKNOWN())")]
        [InlineData("CHOOSEROWS(A1:A1,0,UNKNOWN())")]
        public void FormulaEvaluator_ArraySelectionQualifiesAllRequiredOperands(string formula) {
            using var document = ExcelDocument.Create();
            var sheet = document.AddSheet("Selection");
            sheet.Cell(1, 1).Value(1d);
            sheet.Cell(1, 3).Value(42d);
            sheet.Cell(1, 3).Formula($"IFERROR(SUM({formula}),99)");
            Assert.Equal(0, document.Calculate());
            Assert.True(sheet.TryGetCachedFormulaValue(1, 3, out string? cache));
            Assert.Equal("42", cache);
        }
    }
}
