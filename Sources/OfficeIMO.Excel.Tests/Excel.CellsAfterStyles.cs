using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    /// <summary>
    /// Values written row by row after a range was styled go straight behind the cells before them. Whatever the sheet
    /// gains between two of those writes still has to apply to the next one.
    /// </summary>
    public class ExcelCellsAfterStylesTests {
        // Enough cells for the direct route: the first ones of a sheet always take the full one.
        private const int FirstRows = 200;

        [Fact]
        public void ValuesAndStylesInAnyOrderAreSavedAsWritten() {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = WriteStyledRows(document);
            sheet.Cell(201, 1).Value("two\nlines");
            sheet.Cell(201, 2).Value(new DateTime(2026, 5, 6));
            sheet.Cell(201, 3).Value(true);
            sheet.Cell(203, 2).Value(7);
            sheet.Cell(202, 4).Value("late");
            sheet.Range(201, 1, 203, 4).Bold = true;
            sheet.Cell(203, 2).Value(8);
            sheet.Cell(204, 1).Value(9_007_199_254_740_993L);

            using ExcelDocument saved = ExcelDocument.Load(new MemoryStream(document.ToBytes()));
            ExcelSheet read = saved.Sheets[0];
            Assert.Equal("two\nlines", read.Cell(201, 1).GetValue().Value);
            Assert.True(read.Cell(201, 1).WrapText);
            Assert.True(read.Cell(201, 1).Bold);
            Assert.Equal(new DateTime(2026, 5, 6).ToOADate(), read.Cell(201, 2).GetValue().Value);
            Assert.Equal(true, read.Cell(201, 3).GetValue().Value);
            Assert.Equal("late", read.Cell(202, 4).GetValue().Value);
            Assert.Equal(8d, read.Cell(203, 2).GetValue().Value);
            Assert.True(read.Cell(203, 2).Bold);
            Assert.False(read.Cell(204, 1).Bold);
            Assert.Equal("9007199254740993", read.Cell(204, 1).GetValue().Value);
            Assert.Equal((double)FirstRows, read.Cell(FirstRows, 1).GetValue().Value);
            Assert.True(read.Cell(1, 1).Bold);
            Assert.Empty(saved.ValidateDocument());
        }

        [Fact]
        public void ATableAddedBelowTheWrittenRowsTakesItsHeaderFromTheNextWrite() {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = WriteStyledRows(document);
            sheet.AddTable("A203:B205", hasHeaderRow: true, name: "Below");
            sheet.Cell(203, 1).Value("Renamed");
            sheet.Cell(204, 1).Value(1);

            using ExcelDocument saved = ExcelDocument.Load(new MemoryStream(document.ToBytes()));
            Assert.Equal("Renamed", saved.Sheets[0].Cell(203, 1).GetValue().Value);
            Assert.Contains("name=\"Renamed\"", PackageEntries.ReadText(document.ToBytes(), "xl/tables/table1.xml"));
            Assert.Empty(saved.ValidateDocument());
        }

        [Fact]
        public void ValuesTheSheetCannotHoldAreStillRefused() {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = WriteStyledRows(document);

            Assert.ThrowsAny<ArgumentException>(() => sheet.Cell(201, 1).Value(new string('x', 32_768)));
            Assert.Throws<OverflowException>(() => sheet.Cell(201, 1).Value(new DateTime(50, 1, 1)));
            sheet.Cell(201, 1).Value("kept");

            using ExcelDocument saved = ExcelDocument.Load(new MemoryStream(document.ToBytes()));
            Assert.Equal("kept", saved.Sheets[0].Cell(201, 1).GetValue().Value);
        }

        [Fact]
        public void ADynamicArrayAddedBelowTheWrittenRowsKeepsItsCells() {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = WriteStyledRows(document);
            sheet.SetDynamicArrayFormula("A201", "SEQUENCE(3)");
            document.Calculate();

            Assert.Throws<InvalidOperationException>(() => sheet.Cell(202, 1).Value(5));
            sheet.Cell(204, 1).Value(6);

            Assert.Equal(6d, sheet.Cell(204, 1).GetValue().Value);
            Assert.Equal(2d, sheet.Cell(202, 1).GetValue().Value);
        }

        private static ExcelSheet WriteStyledRows(ExcelDocument document) {
            ExcelSheet sheet = document.AddSheet("Data");
            for (int row = 1; row <= FirstRows; row++) {
                sheet.Cell(row, 1).Value(row);
                sheet.Cell(row, 2).Value("Text " + row);
                if (row == 1) sheet.Range(1, 1, 1, 2).Bold = true;
            }
            return sheet;
        }
    }
}
