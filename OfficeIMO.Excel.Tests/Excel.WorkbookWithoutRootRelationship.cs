using System.IO.Compression;
using System.Text;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void WorkbookFoundByContentTypeListsItsSheets() {
            using var package = new MemoryStream();
            using (ExcelDocument created = ExcelDocument.Create(package)) {
                created.AddSheet("Data").CellValue(1, 1, "kept");
                created.Save();
            }
            using (var archive = new ZipArchive(package, ZipArchiveMode.Update, leaveOpen: true)) {
                archive.GetEntry("_rels/.rels")!.Delete();
                using var writer = new StreamWriter(archive.CreateEntry("_rels/.rels").Open(), new UTF8Encoding(false));
                writer.Write("<?xml version=\"1.0\" encoding=\"UTF-8\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"/>");
            }

            package.Position = 0;
            using ExcelDocument document = ExcelDocument.Load(package);

            ExcelSheet sheet = Assert.Single(document.Sheets);
            Assert.Equal("Data", sheet.Name);
            Assert.True(sheet.TryGetCellText(1, 1, out string text));
            Assert.Equal("kept", text);
        }
    }
}
