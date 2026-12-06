using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Theory]
        [InlineData(true)]
        [InlineData(false)]
        public void ActiveWorksheetObjectMustRemainInItsWorkbook(bool cacheSheets) {
            using var document = ExcelDocument.Create();
            document.SheetCachingEnabled = cacheSheets;
            var original = document.AddSheet("Data");
            var other = document.AddSheet("Other");
            document.ActiveWorksheet(other);
            using var stream = new MemoryStream();
            document.Save(stream);
            document.ActiveWorksheet(original);
            Assert.Equal("Data", document.ActiveWorksheet!.Name);

            using var foreign = ExcelDocument.Create();
            var foreignSheet = foreign.AddSheet("Other");
            Assert.Throws<ArgumentException>(() => document.ActiveWorksheet(foreignSheet));
            Assert.Equal("Data", document.ActiveWorksheet!.Name);

            document.RemoveWorksheet("Data");
            document.AddSheet("Data");
            document.ActiveWorksheet("Other");
            Assert.Throws<ArgumentException>(() => document.ActiveWorksheet(original));
            Assert.Equal("Other", document.ActiveWorksheet!.Name);
            using var saved = new MemoryStream();
            document.Save(saved);
            saved.Position = 0;
            using var reopened = ExcelDocument.Load(saved);
            Assert.Equal("Other", reopened.ActiveWorksheet!.Name);
        }
    }
}
