using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void ExactRowHeightRejectsHeightsExcelCannotStoreInsteadOfClampingThem() {
            using ExcelDocument document = ExcelDocument.Create(Path.Combine(_directoryWithFiles, "ExactRowHeight.xlsx"));
            ExcelSheet sheet = document.AddSheet("Rows");
            sheet.SetExactRowHeight(1, OfficeIMO.OfficeLength.Points(12.345D));

            Assert.Throws<ArgumentOutOfRangeException>(() => sheet.SetExactRowHeight(1, OfficeIMO.OfficeLength.Points(500D)));
            Assert.Throws<ArgumentOutOfRangeException>(() => sheet.SetExactRowHeight(2, OfficeIMO.OfficeLength.Points(409.5D)));

            // The rejected call leaves the existing height untouched and adds no row.
            ExcelRowInfo row = Assert.Single(sheet.GetRowDefinitions());
            Assert.Equal(12.345D, row.Height!.Value.ToLength(sheet).ToPoints(), 3);

            sheet.SetExactRowHeight(2, OfficeIMO.OfficeLength.Points(409D));
            Assert.Equal(409D, sheet.GetRowDefinitions().Single(definition => definition.Index == 2).Height!.Value.ToLength(sheet).ToPoints(), 3);
        }
    }
}
