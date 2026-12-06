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
    }
}
