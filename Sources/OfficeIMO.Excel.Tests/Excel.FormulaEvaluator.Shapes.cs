using System.Globalization;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        // Formulas filled down a column share one compiled shape; each cell must still read its own row.
        [Fact]
        public void Test_FormulaEvaluator_FilledFormulasReadTheirOwnCells() {
            using var document = ExcelDocument.Create();
            ExcelSheet data = document.AddSheet("Data");
            ExcelSheet calc = document.AddSheet("Calc");
            for (int row = 1; row <= 5; row++) {
                data.Cell(row, 1).Value(row);
                data.Cell(row, 2).Value(row * 10);
                // Reads back a cell of the other sheet that is itself a filled formula.
                data.Cell(row, 3).Formula($"Calc!A{row}/2");

                calc.Cell(row, 1).Formula($"Data!A{row}*10+Data!B{row}");
                calc.Cell(row, 2).Formula(row == 1 ? "A1" : $"A{row}+B{row - 1}");
                calc.Cell(row, 3).Formula($"$A{row}*Data!B$1");
                calc.Cell(row, 4).Formula($"SUM($A$1:A{row})");
                calc.Cell(row, 5).Formula($"SUM(A$5:A{row})");
                calc.Cell(row, 7).Formula($"A{row}*2");
                calc.Cell(row, 8).Formula($"IFERROR(VLOOKUP(Data!A{row},Data!$A$1:$B$5,2,FALSE),\"none\")");
                calc.Cell(row, 9).Formula($"Data!C{row}+1");
            }
            // The same text at another position refers to the same cell.
            calc.Cell(1, 6).Formula("A1*2");
            calc.Cell(3, 6).Formula("A1*2");

            document.Calculate();

            for (int row = 1; row <= 5; row++) {
                Assert.Equal(20 * row, ShapeCached(calc, row, 1));
                Assert.Equal(10 * row * (row + 1), ShapeCached(calc, row, 2));
                Assert.Equal(200 * row, ShapeCached(calc, row, 3));
                Assert.Equal(10 * row * (row + 1), ShapeCached(calc, row, 4));
                Assert.Equal(300 - 10 * (row - 1) * row, ShapeCached(calc, row, 5));
                Assert.Equal(40 * row, ShapeCached(calc, row, 7));
                Assert.Equal(10 * row, ShapeCached(calc, row, 8));
                Assert.Equal(10 * row, ShapeCached(data, row, 3));
                Assert.Equal(10 * row + 1, ShapeCached(calc, row, 9));
            }
            Assert.Equal(40, ShapeCached(calc, 1, 6));
            Assert.Equal(40, ShapeCached(calc, 3, 6));

            // A later pass reuses the shapes and reads the edited input from its own cells only.
            data.Cell(3, 1).Value(7);
            document.Calculate();
            Assert.Equal(40, ShapeCached(calc, 2, 1));
            Assert.Equal(100, ShapeCached(calc, 3, 1));
            Assert.Equal(200, ShapeCached(calc, 3, 7));
            Assert.Equal(40, ShapeCached(calc, 4, 8));
            Assert.Equal(30, ShapeCached(calc, 3, 8));
            Assert.Equal(50, ShapeCached(data, 3, 3));
        }

        // Encoding each relative reference lengthens the text; a formula within the length limit still calculates.
        [Fact]
        public void Test_FormulaEvaluator_LongFormulaWhoseShapeExceedsTheLimitCalculates() {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).Value(1);
            sheet.Cell(1, 2).Formula(string.Join("+", Enumerable.Repeat("A1", 2000)));

            document.Calculate();

            Assert.Equal(2000, ShapeCached(sheet, 1, 2));
        }

        private static double ShapeCached(ExcelSheet sheet, int row, int column) {
            Assert.True(sheet.TryGetCachedFormulaValue(row, column, out string? value));
            return double.Parse(value!, NumberStyles.Float, CultureInfo.InvariantCulture);
        }
    }
}
