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
            document.ActiveSheet(other);
            using var stream = new MemoryStream();
            document.Save(stream);
            document.ActiveSheet(original);
            Assert.Equal("Data", document.ActiveSheet!.Name);

            using var foreign = ExcelDocument.Create();
            var foreignSheet = foreign.AddSheet("Other");
            Assert.Throws<ArgumentException>(() => document.ActiveSheet(foreignSheet));
            Assert.Equal("Data", document.ActiveSheet!.Name);

            document.RemoveSheet("Data");
            document.AddSheet("Data");
            document.ActiveSheet(document.GetSheet("Other"));
            Assert.Throws<ArgumentException>(() => document.ActiveSheet(original));
            Assert.Equal("Other", document.ActiveSheet!.Name);
            using var saved = new MemoryStream();
            document.Save(saved);
            saved.Position = 0;
            using var reopened = ExcelDocument.Load(saved);
            Assert.Equal("Other", reopened.ActiveSheet!.Name);
        }
    }
}
