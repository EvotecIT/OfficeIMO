using OfficeIMO.Core.Internal;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        /// <summary>Excel lays out the charts of a file by the version that wrote it, so a new file names a current one and a loaded file keeps its own.</summary>
        [Fact]
        public void LegacyXls_NativeSave_NamesTheVersionThatWroteTheFile() {
            using ExcelDocument plain = ExcelDocument.Create();
            plain.AddSheet("Data").Cell(1, 1).Value(1);
            using ExcelDocument styled = ExcelDocument.Create();
            styled.AddSheet("Data").Cell(1, 1).Value(1).Bold();
            Assert.Equal(new[] { 8, 8 }, new[] { LastSaved(plain), LastSaved(styled) });

            using ExcelDocument loaded = ExcelDocument.Load(Path.Combine(AppContext.BaseDirectory, "Documents", "LegacyXlsCorpus", "apache-poi-testdata", "SimpleWithComments.xls"));
            loaded.Sheets[0].Cell(1, 1).Value("Changed");
            Assert.Equal(3, LastSaved(loaded));

            static int LastSaved(ExcelDocument document) {
                byte[] file = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls });
                Assert.True(OfficeCompoundFileReader.TryRead(file, out OfficeCompoundFile? compound, out string? error), error);
                return compound!.Streams["Workbook"][17] & 15;
            }
        }
    }
}
