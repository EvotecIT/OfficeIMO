using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Excel {
        [Fact]
        public void FormulaEvaluator_ArrayReshapeOmitsRetiredSpillChildren() {
            string fixtures = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus");
            string output = Path.Combine(_directoryWithFiles, "ReshapeAfterSpillRetirement.xlsx");
            using (var workbook = ExcelDocument.Load(Path.Combine(fixtures, "reshape-spill-before.xlsx"))) {
                workbook["Source"].Cell(1, 7).Value(1);
                Assert.Equal(3, workbook.Calculate());
                workbook.Save(output);
            }

            using var native = ExcelDocumentReader.Open(Path.Combine(fixtures, "reshape-spill-after.xlsx"));
            using var recalculated = ExcelDocumentReader.Open(output);
            Assert.Equal(native.GetSheet("Source").ReadRange("A1:E3").Cast<object?>().ToArray(),
                recalculated.GetSheet("Source").ReadRange("A1:E3").Cast<object?>().ToArray());
            Assert.Equal(native.GetSheet("Dependents").ReadRange("A1:A1")[0, 0],
                recalculated.GetSheet("Dependents").ReadRange("A1:A1")[0, 0]);
        }

    [Fact]
    public void FormulaEvaluator_ArrayReshapeMatchesDesktopExcelShapesAndCaches() {
        string source = Path.Combine(_directoryDocuments, "ExcelFormulaCorpus", "array-reshape.xlsx");
        string output = Path.Combine(_directoryWithFiles, "ArrayReshape.xlsx");
        using (var document = ExcelDocument.Load(source)) {
            document.ClearCachedFormulaResults();
            document.Calculate();
            document.Save(output);
        }

        using var native = SpreadsheetDocument.Open(source, false);
        using var recalculated = SpreadsheetDocument.Open(output, false);
        using var nativeValues = ExcelDocument.Load(source, new ExcelLoadOptions { AccessMode = DocumentAccessMode.ReadOnly });
        using var recalculatedValues = ExcelDocument.Load(output, new ExcelLoadOptions { AccessMode = DocumentAccessMode.ReadOnly });
        int formulaCount = 0, cacheCount = 0, richErrorCount = 0;
        foreach (string sheet in new[] { "TOCOL", "TOROW", "WRAPROWS", "WRAPCOLS", "EXPAND" }) {
            var expectedCells = ReadArrayReshapeCells(native.WorkbookPart!, sheet);
            var actualCells = ReadArrayReshapeCells(recalculated.WorkbookPart!, sheet);
            var actualFormulas = recalculatedValues[sheet].GetFormulaCells().ToDictionary(cell => cell.CellReference);
            foreach (Cell anchor in expectedCells.Values.Where(cell => cell.CellFormula != null)) {
                string address = anchor.CellReference!.Value!;
                string nativeRange = anchor.CellFormula!.Reference?.Value ?? address;
                Assert.True(actualFormulas.TryGetValue(address, out var actualFormula) && actualFormula.IsDynamicArray,
                    $"Missing dynamic array formula at {sheet}!{address}.");
                string actualRange = actualCells[address].CellFormula!.Reference?.Value ?? address;
                Assert.True(
                    (nativeRange == address + ":" + address ? address : nativeRange)
                        == (actualRange == address + ":" + address ? address : actualRange),
                    $"{sheet}!{address} spilled to {actualRange}, expected {nativeRange}.");
                formulaCount++;

                if (!ExcelA1.TryParseRange(nativeRange, out int top, out int left, out int bottom, out int right)) {
                    (top, left) = ExcelA1.ParseCellRef(address);
                    (bottom, right) = (top, left);
                }
                for (int row = top; row <= bottom; row++) {
                    for (int column = left; column <= right; column++) {
                        string reference = ExcelA1.CellReference(row, column);
                        Cell expected = expectedCells[reference];
                        Assert.True(actualCells.TryGetValue(reference, out Cell? actual) && actual.CellValue != null,
                            $"Missing calculated cache at {sheet}!{reference}.");
                        Assert.Equal(expected.DataType?.Value ?? CellValues.Number, actual!.DataType?.Value ?? CellValues.Number);
                        Assert.True(expected.CellValue?.Text == actual.CellValue!.Text,
                            $"{sheet}!{reference} yielded {actual.CellValue.Text}, expected {expected.CellValue?.Text}.");
                        cacheCount++;

                        if (expected.ValueMetaIndex == null) continue;
                        var expectedError = nativeValues[sheet].Cell(row, column).GetValue().Value;
                        var actualError = recalculatedValues[sheet].Cell(row, column).GetValue().Value;
                        Assert.Equal("#CALC!", expectedError);
                        Assert.Equal(expectedError, actualError);
                        richErrorCount++;
                    }
                }
            }
        }
        Assert.Equal(170, formulaCount);
        Assert.Equal(832, cacheCount);
        Assert.Equal(15, richErrorCount);
    }

    private static Dictionary<string, Cell> ReadArrayReshapeCells(WorkbookPart part, string sheet) {
        var metadata = part.Workbook!.Sheets!.Elements<Sheet>().Single(item => item.Name == sheet);
        return ((WorksheetPart)part.GetPartById(metadata.Id!)).Worksheet!.GetFirstChild<SheetData>()!
            .Descendants<Cell>().ToDictionary(cell => cell.CellReference!.Value!);
    }
}
