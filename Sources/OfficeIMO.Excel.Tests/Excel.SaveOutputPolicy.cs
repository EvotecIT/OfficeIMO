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
        public void EncryptedStreamSave_ChecksTheEncryptedSize() {
            using var document = ExcelDocument.Create();
            document.AddSheet("Data").Cell(1, 1).Value("Encrypted");
            long plainLength = document.ToBytes().LongLength;

            using var output = new MemoryStream();
            Assert.Throws<IOException>(() => document.Save(output, new ExcelSaveOptions { Password = "secret", MaxOutputBytes = plainLength + 1 }));
            Assert.Equal(0, output.Length);
        }

        [Theory]
        [InlineData(ExcelFileFormat.Xlsx, false)]
        [InlineData(ExcelFileFormat.Xlsx, true)]
        [InlineData(ExcelFileFormat.Xlsb, false)]
        [InlineData(ExcelFileFormat.Xlsb, true)]
        public async Task ForwardOnlyStreamSave_StopsAtMaxOutputBytes(ExcelFileFormat format, bool asynchronous) {
            using var document = ExcelDocument.Create();
            document.AddSheet("Data").Cell(1, 1).Value("Bounded");
            var options = new ExcelSaveOptions { Format = format, MaxOutputBytes = 64 };
            using var received = new MemoryStream();
            // Compression hides the length and cannot seek, as a network destination would.
            using var destination = new System.IO.Compression.DeflateStream(received, System.IO.Compression.CompressionMode.Compress, leaveOpen: true);

            if (asynchronous) await Assert.ThrowsAsync<IOException>(() => document.SaveAsync(destination, options));
            else Assert.Throws<IOException>(() => document.Save(destination, options));
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void RowWriter_StopsAtMaxOutputBytes(bool nestedSaveLimit) {
            var options = nestedSaveLimit
                ? new ExcelWriterOptions { SaveOptions = new ExcelSaveOptions { MaxOutputBytes = 4096 } }
                : new ExcelWriterOptions { MaxOutputBytes = 4096 };
            using var output = new MemoryStream();
            Assert.ThrowsAny<IOException>(() => {
                using var writer = ExcelDocument.CreateWriter(output, options, leaveOpen: true);
                writer.WriteTable("Data", Enumerable.Range(0, 5000), new[] { "Name", "Id" },
                    (row, index) => row.Write("Row " + index).Write(index));
            });
        }

        [Fact]
        public void WriterOptionsClone_KeepsItsOwnStylesAndColumnFormats() {
            var culture = new System.Globalization.CultureInfo("en-US");
            var options = new ExcelWriterOptions {
                Styles = new Dictionary<string, ExcelStyleDefinition> { ["body"] = new ExcelStyleDefinition() },
                ColumnFormat = new ExcelColumnFormatPlan().Add("Amount", ExcelNumberPreset.Currency, culture: culture)
            };
            ExcelWriterOptions copy = options.Clone();
            options.Styles["body"].Bold = true;
            options.ColumnFormat.AddFormat("Missing", "0");
            culture.NumberFormat.CurrencySymbol = "ZZZ";

            Assert.False(copy.Styles!["body"].Bold);
            Assert.DoesNotContain("ZZZ", Assert.Single(copy.ColumnFormat!.Rules).ResolveNumberFormat(), StringComparison.Ordinal);

            options.Styles["body"].Indent = -1;
            Assert.Throws<ArgumentOutOfRangeException>(options.Validate);
            copy.Validate();
        }
    }
}
