using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Save_HonoursFileConflictAndMaxOutputBytes() {
            string directory = Path.Combine(_directoryWithFiles, "SaveOutputPolicy-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(directory);
            string existing = Path.Combine(directory, "existing.xlsx");
            try {
                File.WriteAllText(existing, "Another creator's file");
                using var document = ExcelDocument.Create();
                document.AddSheet("Data").Cell(1, 1).Value("Kept out");

                var refuse = new ExcelSaveOptions { FileConflict = OfficeFileConflictPolicy.Fail };
                Assert.ThrowsAny<IOException>(() => document.SaveCopy(existing, refuse));
                Assert.Equal("Another creator's file", File.ReadAllText(existing));

                using var tooSmall = new MemoryStream();
                Assert.Throws<IOException>(() => document.Save(tooSmall, new ExcelSaveOptions { MaxOutputBytes = 64 }));
            } finally {
                Directory.Delete(directory, recursive: true);
            }
        }

        [Fact]
        public void RowWriter_StopsAtMaxOutputBytes() {
            using var output = new MemoryStream();
            Assert.ThrowsAny<IOException>(() => {
                using var writer = ExcelDocument.CreateWriter(output, new ExcelWriterOptions { MaxOutputBytes = 4096 }, leaveOpen: true);
                writer.WriteTable("Data", Enumerable.Range(0, 5000), new[] { "Name", "Id" },
                    (row, index) => row.Write("Row " + index).Write(index));
            });
        }
    }
}
