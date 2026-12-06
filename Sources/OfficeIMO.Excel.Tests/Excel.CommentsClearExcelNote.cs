using System.IO.Compression;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void ClearingTheLastNoteOfAnExcelWorkbookRemovesItsCommentsPart() {
            string fixture = Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.TestAssets", "Documents", "SpreadsheetXmlCorpus",
                "excel-rich-text-readback.xlsx");
            using var saved = new MemoryStream();
            using (ExcelDocument document = ExcelDocument.Load(new MemoryStream(File.ReadAllBytes(fixture)))) {
                document.Sheets[0].ClearComment("A1");
                document.Save(saved);
            }

            saved.Position = 0;
            using var archive = new ZipArchive(saved, ZipArchiveMode.Read);
            Assert.DoesNotContain(archive.Entries, entry => entry.FullName.StartsWith("xl/comments", StringComparison.OrdinalIgnoreCase));
        }
    }
}
