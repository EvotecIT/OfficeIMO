using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Test_DeferredValues_KeepTheWritesBeforeAValueThatCannotBeStored() {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            for (int row = 1; row <= 127; row++) sheet.Cell(row, 1).Value(row);
            // The value is accepted when recorded and fails only when it is written to the worksheet.
            sheet.Cell(128, 1).Value(new DateTime(99, 1, 1));
            Assert.True(document.IsPackageDeferred);

            // A formula needs the opened package, so the recorded values are written to it first.
            Assert.Throws<OverflowException>(() => sheet.Cell(1, 2).Formula("A1"));

            Assert.Equal(1, sheet.Cell(1, 1).GetValue<int>());
            Assert.Equal(127, sheet.Cell(127, 1).GetValue<int>());
        }
    }
}
