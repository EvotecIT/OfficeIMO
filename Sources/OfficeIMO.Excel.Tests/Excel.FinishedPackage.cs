using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    /// <summary>
    /// A finished save goes to its destination from the buffer it was built in, which the document then keeps as its own
    /// package. Every destination has to get the same bytes, whatever the document does with that buffer afterwards.
    /// </summary>
    public class ExcelFinishedPackageTests {
        private const int Rows = 40_000;

        [Fact]
        public async Task EveryDestinationGetsTheSavedPackageAndTheWorkbookStaysUsable() {
            string folder = Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), "officeimo-" + Guid.NewGuid().ToString("N"))).FullName;
            try {
                using var document = ExcelDocument.Load(new MemoryStream(CreateLargeWorkbook()));
                document.Properties.Title = "First";
                using var stream = new MemoryStream();
                document.Save(stream);
                byte[] first = stream.ToArray();

                // Nothing changed since, so each of these is the package just saved.
                using var asynchronous = new MemoryStream();
                await document.SaveAsync(asynchronous);
                Assert.Equal(first, asynchronous.ToArray());
                string copy = Path.Combine(folder, "copy.xlsx"), asyncCopy = Path.Combine(folder, "async.xlsx"), file = Path.Combine(folder, "file.xlsx");
                document.SaveCopy(copy);
                Assert.Equal(first, File.ReadAllBytes(copy));
                await document.SaveCopyAsync(asyncCopy);
                Assert.Equal(first, File.ReadAllBytes(asyncCopy));
                Assert.Equal(first, document.ToBytes());

                // Reading and editing start from the saved package.
                Assert.Equal((double)Rows, document.Sheets[0].Cell(Rows, 1).GetValue().Value);
                document.Properties.Title = "Second";
                document.Sheets[0].Cell(1, 1).Value(-1);
                document.Save(file);

                AssertWorkbook(first, "First", 1);
                AssertWorkbook(File.ReadAllBytes(file), "Second", -1);
            } finally {
                Directory.Delete(folder, recursive: true);
            }
        }

        [Fact]
        public void ADestinationThatSavesTheWorkbookAgainWhileItIsWrittenStillGetsItsOwnPackage() {
            using var document = ExcelDocument.Load(new MemoryStream(CreateLargeWorkbook()));
            document.Properties.Title = "Outer";
            using var inner = new MemoryStream();
            bool entered = false;
            using var outer = new WriteCallbackStream(() => {
                if (entered) return;
                entered = true;
                document.Properties.Title = "Inner";
                document.Sheets[0].Cell(1, 1).Value(-1);
                document.Save(inner);
                document.Sheets[0].Cell(1, 1).Value(-2);
                document.Save(new MemoryStream());
            });

            document.Save(outer);

            AssertWorkbook(outer.ToArray(), "Outer", 1);
            AssertWorkbook(inner.ToArray(), "Inner", -1);
        }

        [Fact]
        public void ARefusedFileSaveLeavesTheExistingFileAndTheNextSaveWritesTheEdit() {
            string path = Path.Combine(Path.GetTempPath(), "officeimo-" + Guid.NewGuid().ToString("N") + ".xlsx");
            byte[] existing = { 1, 2, 3 };
            File.WriteAllBytes(path, existing);
            try {
                using var document = ExcelDocument.Load(new MemoryStream(CreateLargeWorkbook()));
                document.Properties.Title = "Edited";

                Assert.ThrowsAny<IOException>(() => document.Save(path, new ExcelSaveOptions { FileConflict = OfficeFileConflictPolicy.Fail }));
                Assert.Equal(existing, File.ReadAllBytes(path));

                document.Save(path);
                AssertWorkbook(File.ReadAllBytes(path), "Edited", 1);
            } finally {
                File.Delete(path);
            }
        }

        [Fact]
        public void ANewWorkbookSavedToAStreamCanBeSavedAgainToFilesOfEitherType() {
            string folder = Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), "officeimo-" + Guid.NewGuid().ToString("N"))).FullName;
            try {
                using var document = ExcelDocument.Create();
                FillLargeSheet(document);
                using var stream = new MemoryStream();
                document.Save(stream);
                byte[] first = stream.ToArray();

                string copy = Path.Combine(folder, "copy.xlsx"), file = Path.Combine(folder, "file.xlsx"), template = Path.Combine(folder, "file.xltx");
                document.SaveCopy(copy);
                document.Save(file);
                document.Save(template);

                Assert.Equal(first, File.ReadAllBytes(copy));
                using (var resaved = ExcelDocument.Load(file)) {
                    Assert.Equal((double)Rows, resaved.Sheets[0].Cell(Rows, 1).GetValue().Value);
                }
                Assert.Contains("spreadsheetml.template.main+xml", PackageEntries.ReadText(File.ReadAllBytes(template), "[Content_Types].xml"));
                using var saved = ExcelDocument.Load(template);
                Assert.Equal((double)Rows, saved.Sheets[0].Cell(Rows, 1).GetValue().Value);
            } finally {
                Directory.Delete(folder, recursive: true);
            }
        }

        // Random text barely compresses, so the package spans more than one of the megabyte chunks it is built in.
        private static byte[] CreateLargeWorkbook() {
            using var document = ExcelDocument.Create();
            FillLargeSheet(document);
            byte[] package = document.ToBytes();
            Assert.True(package.Length > 2 * 1024 * 1024);
            return package;
        }

        private static void FillLargeSheet(ExcelDocument document) {
            var random = new Random(11);
            var bytes = new byte[48];
            ExcelSheet sheet = document.AddSheet("Data");
            for (int row = 1; row <= Rows; row++) {
                random.NextBytes(bytes);
                sheet.Cell(row, 1).Value(row);
                sheet.Cell(row, 2).Value(Convert.ToBase64String(bytes));
            }
        }

        private static void AssertWorkbook(byte[] package, string title, double firstCell) {
            using var document = ExcelDocument.Load(new MemoryStream(package));
            Assert.Equal(title, document.Properties.Title);
            // Reading the last row decodes and checks the whole worksheet part.
            ExcelSheet sheet = document.Sheets[0];
            Assert.Equal(firstCell, sheet.Cell(1, 1).GetValue().Value);
            Assert.Equal((double)Rows, sheet.Cell(Rows, 1).GetValue().Value);
            Assert.Equal(64, Assert.IsType<string>(sheet.Cell(Rows, 2).GetValue().Value).Length);
        }

        private sealed class WriteCallbackStream(Action onWrite) : MemoryStream {
            public override void Write(byte[] buffer, int offset, int count) {
                onWrite();
                base.Write(buffer, offset, count);
            }
        }
    }
}
